#!/usr/bin/env python3
"""LocalConvert: a private file converter that runs entirely on your own computer.

Nothing is uploaded anywhere. This script never opens a network connection. It
hands your files to programs installed on your machine and writes the results
next to the originals (or into a folder you choose).

  Engine        Handles                                          Install (Windows)
  LibreOffice   Word, Excel, PowerPoint, OpenDocument,           winget install -e --id TheDocumentFoundation.LibreOffice
                Publisher (.pub), Visio, Pages/Numbers/Keynote, SVG
  FFmpeg        audio and video                                  winget install -e --id Gyan.FFmpeg
  Pillow        images (png, jpg, webp, avif, heic, ...)         pip install pillow pillow-heif
  PyMuPDF       PDF to images/text, documents to page images     pip install pymupdf
  pdf2docx      PDF to Word (optional)                           pip install pdf2docx
  pandoc        Markdown to/from Word, HTML, ... (optional)      winget install -e --id JohnMacFarlane.Pandoc
  calibre       e-books: epub, mobi, azw3 (optional)             winget install -e --id calibre.calibre
  tkinterdnd2   drag and drop in the window (optional)           pip install tkinterdnd2

macOS: brew install --cask libreoffice calibre && brew install ffmpeg pandoc
Linux: sudo apt install libreoffice ffmpeg pandoc calibre python3-tk

Usage
  double-click this file (Windows), or: python localconvert.pyw    open the window
  python localconvert.pyw FILE... --to pdf [--out FOLDER]          convert in a terminal
  python localconvert.pyw --list                                   every supported conversion
  python localconvert.pyw --check                                  which engines were found
  python localconvert.pyw --shortcuts                              desktop and Start menu icons (Windows)
"""

from __future__ import annotations

import argparse
import codecs
import glob
import importlib.util
import json
import os
import queue
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

APP = "LocalConvert"
IS_WIN = os.name == "nt"
IS_MAC = sys.platform == "darwin"
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


class ConversionError(Exception):
    pass


class Cancelled(Exception):
    pass


# --------------------------------------------------------------------------
# Finding the conversion engines
# --------------------------------------------------------------------------

def _win_dirs():
    out = []
    for key in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)", "LOCALAPPDATA"):
        value = os.environ.get(key)
        if value and value not in out:
            out.append(value)
    return out


def _first_file(paths):
    for p in paths:
        if p and os.path.isfile(p):
            return p
    return None


def _find_soffice():
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if not found and IS_WIN:
        found = _first_file(os.path.join(d, "LibreOffice", "program", "soffice.exe") for d in _win_dirs())
    if not found and IS_MAC:
        found = _first_file(["/Applications/LibreOffice.app/Contents/MacOS/soffice"])
    if found and IS_WIN:
        # soffice.com is the console build of the launcher; unlike soffice.exe it
        # reliably waits until the conversion has finished.
        com = os.path.splitext(found)[0] + ".com"
        if os.path.isfile(com):
            return com
    return found


def _find_ffmpeg_tool(name):
    found = shutil.which(name)
    if found:
        return found
    exe = name + (".exe" if IS_WIN else "")
    candidates = []
    if IS_WIN:
        local = os.environ.get("LOCALAPPDATA", "")
        if local:
            candidates.append(os.path.join(local, "Microsoft", "WinGet", "Links", exe))
            candidates += glob.glob(os.path.join(local, "Microsoft", "WinGet", "Packages", "*FFmpeg*", "**", "bin", exe),
                                    recursive=True)
        candidates += [os.path.join(d, "ffmpeg", "bin", exe) for d in _win_dirs()]
        candidates.append(os.path.join("C:\\", "ffmpeg", "bin", exe))
    elif IS_MAC:
        candidates += [f"/opt/homebrew/bin/{name}", f"/usr/local/bin/{name}"]
    return _first_file(candidates)


def _find_pandoc():
    found = shutil.which("pandoc")
    if not found and IS_WIN:
        found = _first_file(os.path.join(d, "Pandoc", "pandoc.exe") for d in _win_dirs())
    if not found and IS_MAC:
        found = _first_file(["/opt/homebrew/bin/pandoc", "/usr/local/bin/pandoc"])
    return found


def _find_calibre():
    found = shutil.which("ebook-convert")
    if not found and IS_WIN:
        found = _first_file(os.path.join(d, sub, "ebook-convert.exe")
                            for d in _win_dirs() for sub in ("Calibre2", "calibre"))
    if not found and IS_MAC:
        found = _first_file(["/Applications/calibre.app/Contents/MacOS/ebook-convert"])
    return found


def _has_module(name):
    try:
        return importlib.util.find_spec(name) is not None
    except (ImportError, ValueError):
        return False


class Tools:
    """Which engines exist on this computer."""

    def __init__(self):
        self.soffice = _find_soffice()
        self.ffmpeg = _find_ffmpeg_tool("ffmpeg")
        self.ffprobe = _find_ffmpeg_tool("ffprobe")
        self.pandoc = _find_pandoc()
        self.calibre = _find_calibre()

        self.pillow = self.heif = self.avif = False
        try:
            from PIL import Image, features  # noqa: F401
            self.pillow = True
            try:
                self.avif = bool(features.check("avif"))
            except Exception:
                self.avif = False
            try:
                import pillow_heif
                pillow_heif.register_heif_opener()
                self.heif = True
            except Exception:
                self.heif = False
        except Exception:
            pass

        self.pymupdf = None
        try:
            import pymupdf
            self.pymupdf = pymupdf
        except Exception:
            try:
                import fitz  # older PyMuPDF releases
                self.pymupdf = fitz
            except Exception:
                pass

        self.pdf2docx = _has_module("pdf2docx")

        self.available = {
            "libreoffice": bool(self.soffice),
            "ffmpeg": bool(self.ffmpeg),
            "pillow": self.pillow,
            "heif": self.heif,
            "avif": self.avif,
            "pymupdf": self.pymupdf is not None,
            "pdf2docx": self.pdf2docx,
            "pandoc": bool(self.pandoc),
            "calibre": bool(self.calibre),
        }


NICE = {
    "libreoffice": "LibreOffice", "ffmpeg": "FFmpeg", "pillow": "Pillow", "heif": "pillow-heif",
    "avif": "Pillow 11.3+ (AVIF)", "pymupdf": "PyMuPDF", "pdf2docx": "pdf2docx",
    "pandoc": "pandoc", "calibre": "calibre",
}

INSTALL = {
    "libreoffice": ("winget install -e --id TheDocumentFoundation.LibreOffice",
                    "brew install --cask libreoffice", "sudo apt install libreoffice"),
    "ffmpeg": ("winget install -e --id Gyan.FFmpeg", "brew install ffmpeg", "sudo apt install ffmpeg"),
    "pillow": ("pip install pillow",) * 3,
    "heif": ("pip install pillow-heif",) * 3,
    "avif": ("pip install --upgrade pillow",) * 3,
    "pymupdf": ("pip install pymupdf",) * 3,
    "pdf2docx": ("pip install pdf2docx",) * 3,
    "pandoc": ("winget install -e --id JohnMacFarlane.Pandoc", "brew install pandoc", "sudo apt install pandoc"),
    "calibre": ("winget install -e --id calibre.calibre", "brew install --cask calibre", "sudo apt install calibre"),
}


def install_hint(name):
    win, mac, linux = INSTALL[name]
    return win if IS_WIN else mac if IS_MAC else linux


# --------------------------------------------------------------------------
# Running external programs (cancellable, no console windows on Windows)
# --------------------------------------------------------------------------

class Ctx:
    """Shared state for one batch: the engines, and a way to stop it."""

    def __init__(self, tools):
        self.tools = tools
        self.cancelled = False
        self._proc = None
        self._lock = threading.Lock()

    def check(self):
        if self.cancelled:
            raise Cancelled()

    def cancel(self):
        self.cancelled = True
        with self._lock:
            proc = self._proc
        if proc is not None and proc.poll() is None:
            kill_tree(proc)


def kill_tree(proc):
    try:
        if IS_WIN:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=NO_WINDOW)
        else:
            os.killpg(proc.pid, signal.SIGKILL)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


def run_cmd(cmd, ctx, timeout=900, cwd=None):
    ctx.check()
    kwargs = dict(stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE, cwd=cwd)
    if IS_WIN:
        kwargs["creationflags"] = NO_WINDOW
    else:
        kwargs["start_new_session"] = True
    with ctx._lock:
        proc = subprocess.Popen([str(c) for c in cmd], **kwargs)
        ctx._proc = proc
    try:
        out, err = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        kill_tree(proc)
        proc.communicate()
        raise ConversionError(f"{Path(cmd[0]).stem} took too long and was stopped.")
    finally:
        with ctx._lock:
            ctx._proc = None
    ctx.check()
    out_s = out.decode("utf-8", "replace")
    err_s = err.decode("utf-8", "replace")
    if proc.returncode != 0:
        lines = [line for line in (err_s or out_s).strip().splitlines() if line.strip()]
        raise ConversionError(f"{Path(cmd[0]).stem} reported an error:\n" + "\n".join(lines[-6:]))
    return out_s, err_s


def unique_path(path):
    path = Path(path)
    if not path.exists():
        return path
    i = 1
    while True:
        candidate = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not candidate.exists():
            return candidate
        i += 1


def is_utf8(path, limit=8 * 1024 * 1024):
    decoder = codecs.getincrementaldecoder("utf-8")()
    try:
        with open(path, "rb") as f:
            decoder.decode(f.read(limit), final=False)
        return True
    except UnicodeDecodeError:
        return False


# --------------------------------------------------------------------------
# LibreOffice: documents, spreadsheets, slides, Publisher, Visio, SVG
# --------------------------------------------------------------------------

LO_FILTERS = {
    "writer": {"pdf": "pdf:writer_pdf_Export", "docx": "docx:MS Word 2007 XML", "odt": "odt:writer8",
               "doc": "doc:MS Word 97", "rtf": "rtf:Rich Text Format", "txt": "txt:Text (encoded):UTF8",
               "html": "html:HTML (StarWriter)", "epub": "epub:EPUB"},
    "calc": {"xlsx": "xlsx:Calc MS Excel 2007 XML", "ods": "ods:calc8", "xls": "xls:MS Excel 97",
             "csv": "csv:Text - txt - csv (StarCalc):44,34,76,1", "pdf": "pdf:calc_pdf_Export",
             "html": "html:HTML (StarCalc)"},
    "impress": {"pdf": "pdf:impress_pdf_Export", "pptx": "pptx:Impress MS PowerPoint 2007 XML",
                "odp": "odp:impress8", "ppt": "ppt:MS PowerPoint 97"},
    "draw": {"pdf": "pdf:draw_pdf_Export", "odg": "odg:draw8"},
}


def lo_profile_uri():
    # A private LibreOffice profile, so conversions work even while you have
    # LibreOffice open, and your own settings are never touched.
    profile = Path(tempfile.gettempdir()) / "localconvert-libreoffice-profile"
    profile.mkdir(parents=True, exist_ok=True)
    return profile.resolve().as_uri()


def lo_infilter(src):
    ext = canon(src.suffix)
    if ext in ("csv", "tsv"):
        sep = "44" if ext == "csv" else "9"
        enc = "76" if is_utf8(src) else "1"  # UTF-8, otherwise Windows-1252
        return f"Text - txt - csv (StarCalc):{sep},34,{enc},1"
    if ext == "html":
        return "HTML (StarWriter)"  # open as a normal document, not a web page
    if ext == "txt":
        return "Text (encoded):UTF8" if is_utf8(src) else "Text (encoded):MS_1252"
    return None


def lo_convert(src, dst, ctx, export_filter):
    with tempfile.TemporaryDirectory(prefix="localconvert-") as td:
        work_in, work_out = Path(td, "in"), Path(td, "out")
        work_in.mkdir()
        work_out.mkdir()
        # Convert a private copy, so LibreOffice never writes lock files next to your original.
        local = work_in / src.name
        shutil.copy2(src, local)
        cmd = [ctx.tools.soffice, "-env:UserInstallation=" + lo_profile_uri(), "--headless", "--invisible",
               "--nodefault", "--nolockcheck", "--nologo", "--norestore"]
        infilter = lo_infilter(src)
        if infilter:
            cmd.append("--infilter=" + infilter)
        cmd += ["--convert-to", export_filter, "--outdir", str(work_out), str(local)]
        out, err = run_cmd(cmd, ctx)
        produced = []
        deadline = time.time() + 15
        while time.time() < deadline:
            produced = [p for p in work_out.iterdir() if p.is_file()]
            if produced:
                break
            time.sleep(0.25)
        if not produced:
            detail = (err or out).strip()
            msg = ("LibreOffice could not convert this file. It may be damaged, password-protected, "
                   "or a variant LibreOffice cannot read.")
            raise ConversionError(msg + (f"\n{detail[-500:]}" if detail else ""))
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(produced[0]), str(dst))
    return [dst]


def lo_handler(family, out):
    export_filter = LO_FILTERS[family][out]
    return lambda src, dst, ctx: lo_convert(src, dst, ctx, export_filter)


def chain(first, mid_ext, second):
    """Convert through an intermediate format (e.g. .pub -> .pdf -> .png pages)."""
    def run(src, dst, ctx):
        with tempfile.TemporaryDirectory(prefix="localconvert-") as td:
            mid = Path(td) / f"{src.stem}.{mid_ext}"
            first(src, mid, ctx)
            ctx.check()
            return second(mid, dst, ctx)
    return run


# --------------------------------------------------------------------------
# PDF (PyMuPDF, pdf2docx)
# --------------------------------------------------------------------------

def open_pdf(src, ctx):
    doc = ctx.tools.pymupdf.open(str(src))
    if doc.needs_pass:
        doc.close()
        raise ConversionError("This PDF is password-protected.")
    if doc.page_count == 0:
        doc.close()
        raise ConversionError("This PDF has no pages.")
    return doc


def page_dpi(page, base=200, max_pixels=40_000_000):
    # 200 dpi, lowered for very large pages (posters) to keep images a sane size.
    area_sq_in = max(page.rect.width * page.rect.height / (72 * 72), 1e-6)
    return int(max(36, min(base, (max_pixels / area_sq_in) ** 0.5)))


def pdf_pages_handler(fmt):
    def run(src, dst, ctx):
        doc = open_pdf(src, ctx)
        folder = None
        try:
            n = doc.page_count
            if n == 1:
                outs = [dst]
            else:
                folder = unique_path(dst.with_name(f"{dst.stem}-{fmt}-pages"))
                folder.mkdir(parents=True)
                width = len(str(n))
                outs = [folder / f"{dst.stem}-{i:0{width}d}.{fmt}" for i in range(1, n + 1)]
            for page, out in zip(doc, outs):
                ctx.check()
                pix = page.get_pixmap(dpi=page_dpi(page), alpha=False)
                if fmt == "jpg":
                    pix.save(str(out), jpg_quality=90)
                else:
                    pix.save(str(out))
            return outs
        except BaseException:
            if folder is not None:
                shutil.rmtree(folder, ignore_errors=True)
            raise
        finally:
            doc.close()
    return run


def pdf_to_text(src, dst, ctx):
    doc = open_pdf(src, ctx)
    try:
        text = "\n\n".join(page.get_text() for page in doc)
    finally:
        doc.close()
    if not text.strip():
        raise ConversionError("This PDF has no selectable text. It looks like a scan, which would need OCR.")
    dst.write_text(text, encoding="utf-8")
    return [dst]


def pdf_to_docx(src, dst, ctx):
    import logging
    logging.disable(logging.WARNING)  # pdf2docx is very chatty
    from pdf2docx import Converter
    if ctx.tools.pymupdf is not None:
        open_pdf(src, ctx).close()  # clear error for locked/empty PDFs
    converter = Converter(str(src))
    try:
        converter.convert(str(dst))
    finally:
        converter.close()
    return [dst]


# --------------------------------------------------------------------------
# Images (Pillow)
# --------------------------------------------------------------------------

PIL_FORMAT = {"png": "PNG", "jpg": "JPEG", "webp": "WEBP", "avif": "AVIF", "bmp": "BMP",
              "gif": "GIF", "tiff": "TIFF", "ico": "ICO", "pdf": "PDF"}
LOSSLESS_SOURCES = {"png", "gif", "bmp", "tiff", "ico", "ppm", "pgm", "pbm", "tga", "psd"}
ANIMATABLE = {"gif", "webp", "png"}


def has_alpha(im):
    return im.mode in ("RGBA", "LA", "PA", "RGBa", "La") or "transparency" in im.info


def to_8bit(im):
    if im.mode.startswith("I;16") or im.mode in ("I", "F"):
        return im.convert("I").point(lambda v: v * (1 / 257)).convert("L")
    if im.mode not in ("1", "L", "LA", "P", "PA", "RGB", "RGBA", "CMYK"):
        return im.convert("RGBA" if has_alpha(im) else "RGB")
    return im


def flatten(im, background=(255, 255, 255)):
    """Remove transparency by placing the image on white (for JPEG, BMP, PDF)."""
    im = to_8bit(im)
    if has_alpha(im):
        rgba = im.convert("RGBA")
        base = _new_image("RGB", rgba.size, background)
        base.paste(rgba, mask=rgba.getchannel("A"))
        return base
    return im.convert("RGB")


def _new_image(*args):
    from PIL import Image
    return Image.new(*args)


def pad_square(im):
    im = im.convert("RGBA")
    side = max(im.size)
    canvas = _new_image("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
    return canvas


def save_image(img, dst, out, src_ext, info):
    kwargs = {}
    if out == "jpg":
        kwargs = dict(quality=92, optimize=True)
    elif out == "webp":
        kwargs = dict(lossless=True) if src_ext in LOSSLESS_SOURCES else dict(quality=90)
        kwargs["method"] = 4
    elif out == "avif":
        kwargs = dict(quality=80)
    elif out == "tiff":
        kwargs = dict(compression="tiff_lzw")
    elif out == "ico":
        side = img.width
        kwargs = dict(sizes=[(s, s) for s in (16, 24, 32, 48, 64, 128, 256) if s <= side] or [(side, side)])
    extras = {}
    if out in ("jpg", "png", "webp", "avif", "tiff") and info.get("icc_profile"):
        extras["icc_profile"] = info["icc_profile"]
    if out in ("jpg", "png", "webp", "avif") and info.get("exif"):
        extras["exif"] = info["exif"]
    try:
        img.save(dst, PIL_FORMAT[out], **kwargs, **extras)
    except (OSError, ValueError, TypeError, KeyError):
        if not extras:
            raise
        img.save(dst, PIL_FORMAT[out], **kwargs)  # retry without metadata


def image_handler(out):
    def run(src, dst, ctx):
        from PIL import Image, ImageOps
        src_ext = canon(src.suffix)
        if out == "pdf":
            return images_to_pdf([src], dst, ctx)
        with Image.open(src) as im:
            animated = getattr(im, "n_frames", 1) > 1 and getattr(im, "is_animated", False)
            if animated and out in ANIMATABLE:
                kwargs = dict(save_all=True, loop=im.info.get("loop", 0))
                if out == "webp":
                    if src_ext in LOSSLESS_SOURCES:
                        kwargs["lossless"] = True
                    else:
                        kwargs["quality"] = 90
                im.save(dst, PIL_FORMAT[out], **kwargs)
                return [dst]
            info = dict(im.info)
            img = ImageOps.exif_transpose(im)
            if img is None:  # very old Pillow returns None when nothing changes
                img = im.copy()
            if img.info.get("exif") is not None:
                info["exif"] = img.info.get("exif")
            if out in ("jpg", "bmp"):
                img = flatten(img)
            elif out == "png":
                if img.mode == "CMYK" or not (img.mode in ("1", "L", "LA", "P", "RGB", "RGBA")
                                              or img.mode.startswith("I;16")):
                    img = to_8bit(img).convert("RGBA" if has_alpha(img) else "RGB")
            elif out in ("webp", "avif", "gif"):
                img = to_8bit(img).convert("RGBA" if has_alpha(img) else "RGB")
            elif out == "tiff":
                img = to_8bit(img) if img.mode not in ("CMYK",) else img
            elif out == "ico":
                img = to_8bit(img)
                img = pad_square(img)
                if img.width > 256:
                    img = img.resize((256, 256), Image.LANCZOS)
            save_image(img, dst, out, src_ext, info)
        return [dst]
    return run


def images_to_pdf(srcs, dst, ctx):
    from PIL import Image, ImageOps
    pages = []
    for src in srcs:
        ctx.check()
        with Image.open(src) as im:
            img = ImageOps.exif_transpose(im) or im
            pages.append(flatten(img))
    # Size pages so the longest side is about 11 inches (letter/A4-ish), unless
    # that would mean upscaling past 72 dpi.
    longest = max(max(p.size) for p in pages)
    resolution = max(72.0, longest / 11.0)
    pages[0].save(dst, "PDF", save_all=True, append_images=pages[1:], resolution=resolution)
    return [dst]


# --------------------------------------------------------------------------
# Audio and video (FFmpeg)
# --------------------------------------------------------------------------

AUDIO_ARGS = {
    "mp3": ["-c:a", "libmp3lame", "-q:a", "2"],
    "wav": ["-c:a", "pcm_s16le"],
    "flac": ["-c:a", "flac"],
    "ogg": ["-c:a", "libvorbis", "-q:a", "5"],
    "m4a": ["-c:a", "aac", "-b:a", "192k"],
    "opus": ["-c:a", "libopus", "-b:a", "128k"],
}

EVEN_SIZE = "scale=trunc(iw/2)*2:trunc(ih/2)*2"
H264 = ["-c:v", "libx264", "-preset", "veryfast", "-crf", "21", "-pix_fmt", "yuv420p", "-vf", EVEN_SIZE]
VIDEO_ARGS = {
    "mp4": H264 + ["-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart"],
    "mov": H264 + ["-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart"],
    "mkv": H264 + ["-c:a", "aac", "-b:a", "192k"],
    "webm": ["-c:v", "libvpx-vp9", "-crf", "33", "-b:v", "0", "-row-mt", "1", "-deadline", "good",
             "-cpu-used", "4", "-pix_fmt", "yuv420p", "-vf", EVEN_SIZE, "-c:a", "libopus", "-b:a", "128k"],
    "avi": ["-c:v", "mpeg4", "-vtag", "xvid", "-q:v", "3", "-c:a", "libmp3lame", "-q:a", "3"],
}
GIF_FILTER = ("fps=12,scale='min(720,iw)':-1:flags=lanczos,split[a][b];"
              "[a]palettegen=stats_mode=diff[p];[b][p]paletteuse=dither=bayer:bayer_scale=4")
# Container-only changes that can skip re-encoding (instant and lossless).
REMUX = {"mp4": ({"h264", "hevc"}, {"aac", "mp3"}), "mov": ({"h264", "hevc"}, {"aac", "mp3"}), "mkv": (None, None)}


def ff_base(ctx):
    return [ctx.tools.ffmpeg, "-hide_banner", "-loglevel", "error", "-nostdin", "-y"]


def probe_streams(src, ctx):
    if not ctx.tools.ffprobe:
        return None
    try:
        out, _ = run_cmd([ctx.tools.ffprobe, "-v", "error", "-show_entries",
                          "stream=index,codec_type,codec_name:stream_disposition=attached_pic",
                          "-of", "json", str(src)], ctx, timeout=120)
        return json.loads(out).get("streams", [])
    except (ConversionError, ValueError):
        return None


def ff_audio(out):
    def run(src, dst, ctx):
        cmd = ff_base(ctx) + ["-i", str(src), "-map", "0:a:0", "-vn", "-sn", "-dn"] + AUDIO_ARGS[out] + [str(dst)]
        try:
            run_cmd(cmd, ctx, timeout=None)
        except ConversionError as e:
            if "matches no streams" in str(e):
                raise ConversionError("This file has no audio track.") from None
            raise
        return [dst]
    return run


def ff_video(out):
    def run(src, dst, ctx):
        streams = probe_streams(src, ctx)
        vmap = "0:v:0"
        if streams is not None:
            videos = [s for s in streams if s.get("codec_type") == "video"
                      and not s.get("disposition", {}).get("attached_pic")]
            audios = [s for s in streams if s.get("codec_type") == "audio"]
            if not videos:
                raise ConversionError("This file has no video track. Pick an audio format instead.")
            vmap = f"0:{videos[0]['index']}"
            if out in REMUX:
                ok_v, ok_a = REMUX[out]
                vcodec = videos[0].get("codec_name")
                if (ok_v is None or vcodec in ok_v) and (ok_a is None or all(a.get("codec_name") in ok_a for a in audios)):
                    cmd = ff_base(ctx) + ["-i", str(src), "-map", vmap, "-map", "0:a?", "-c", "copy"]
                    if out in ("mp4", "mov"):
                        if vcodec == "hevc":
                            cmd += ["-tag:v", "hvc1"]
                        cmd += ["-movflags", "+faststart"]
                    try:
                        run_cmd(cmd + [str(dst)], ctx, timeout=None)
                        return [dst]
                    except ConversionError:
                        dst.unlink(missing_ok=True)  # fall back to re-encoding
        if out == "gif":
            cmd = ff_base(ctx) + ["-i", str(src), "-map", vmap, "-vf", GIF_FILTER, "-loop", "0", str(dst)]
        else:
            cmd = ff_base(ctx) + ["-i", str(src), "-map", vmap, "-map", "0:a?"] + VIDEO_ARGS[out] + [str(dst)]
        run_cmd(cmd, ctx, timeout=None)
        return [dst]
    return run


# --------------------------------------------------------------------------
# Markdown and friends (pandoc), e-books (calibre)
# --------------------------------------------------------------------------

PANDOC_TO = {"docx": "docx", "odt": "odt", "html": "html", "epub": "epub", "rtf": "rtf", "txt": "plain", "md": "gfm"}
PANDOC_FROM = {"md": "markdown", "rst": "rst", "org": "org", "docx": "docx", "odt": "odt", "html": "html", "epub": "epub"}


def pandoc_handler(out):
    def run(src, dst, ctx):
        cmd = [ctx.tools.pandoc, str(src.resolve()), "-o", dst.name, "-t", PANDOC_TO[out],
               "--resource-path", str(src.resolve().parent)]
        src_fmt = PANDOC_FROM.get(canon(src.suffix))
        if src_fmt:
            cmd += ["-f", src_fmt]
        if out in ("html", "rtf"):
            cmd.append("--standalone")
        if out == "html":
            cmd += ["--metadata", f"pagetitle={src.stem}"]
        if out == "md":
            cmd += ["--wrap=none", "--extract-media", f"{dst.stem}_media"]
        run_cmd(cmd, ctx, cwd=str(dst.parent))
        return [dst]
    return run


def calibre_handler(out):
    def run(src, dst, ctx):
        run_cmd([ctx.tools.calibre, str(src), str(dst)], ctx, timeout=None)
        return [dst]
    return run


# --------------------------------------------------------------------------
# The conversion table
# --------------------------------------------------------------------------

def E(s):
    return s.split()


WRITER_IN = E("doc docx docm dot dotx odt ott fodt rtf txt wpd wps pages html htm")
CALC_IN = E("xls xlsx xlsm xlsb ods ots fods csv tsv numbers")
IMPRESS_IN = E("ppt pptx pptm pps ppsx pot potx odp otp fodp key")
DRAW_IN = E("pub vsd vsdx vdx odg otg fodg cdr")
IMAGE_IN = E("png jpg jpeg jfif webp bmp gif tif tiff ico psd tga ppm pgm pbm")
HEIF_IN = E("heic heif")
AVIF_IN = ["avif"]
AUDIO_IN = E("mp3 wav flac ogg oga m4a aac opus wma aiff aif amr ac3 mka")
VIDEO_IN = E("mp4 mkv mov avi webm wmv flv m4v mpg mpeg 3gp ts mts m2ts ogv vob")
MARKUP_IN = E("md markdown rst org")
EBOOK_IN = E("epub mobi azw azw3 fb2")
AUDIO_OUT = E("mp3 wav flac ogg m4a opus")

SAME_AS = {"jpeg": "jpg", "jfif": "jpg", "tif": "tiff", "htm": "html", "markdown": "md", "aif": "aiff", "oga": "ogg"}


def canon(ext):
    ext = ext.lower().lstrip(".")
    return SAME_AS.get(ext, ext)


class Route:
    __slots__ = ("func", "needs", "note")

    def __init__(self, func, needs, note=""):
        self.func, self.needs, self.note = func, tuple(needs), note


ROUTES: dict = {}  # input ext -> {output ext -> [Route, ...]} in preference order


def add(ins, outs, needs, make, note=""):
    for i in ins:
        for o in outs:
            if canon(i) == o:
                continue
            ROUTES.setdefault(i, {}).setdefault(o, []).append(Route(make(i, o), needs, note))


def build_routes():
    pages = "one image per page"
    to_pdf_then = lambda family: (lambda i, o: chain(lo_handler(family, "pdf"), "pdf", pdf_pages_handler(o)))

    add(WRITER_IN, E("pdf docx odt doc rtf txt html epub"), ["libreoffice"], lambda i, o: lo_handler("writer", o))
    add(E("docx odt html htm"), ["md"], ["pandoc"], lambda i, o: pandoc_handler(o))
    add(WRITER_IN, E("png jpg"), ["libreoffice", "pymupdf"], to_pdf_then("writer"), pages)

    add(CALC_IN, E("xlsx ods xls csv pdf html"), ["libreoffice"], lambda i, o: lo_handler("calc", o))

    add(IMPRESS_IN, E("pdf pptx odp ppt"), ["libreoffice"], lambda i, o: lo_handler("impress", o))
    add(IMPRESS_IN, E("png jpg"), ["libreoffice", "pymupdf"], to_pdf_then("impress"), pages)

    add(DRAW_IN, E("pdf odg"), ["libreoffice"], lambda i, o: lo_handler("draw", o))
    add(DRAW_IN, E("png jpg"), ["libreoffice", "pymupdf"], to_pdf_then("draw"), pages)
    add(["svg"], ["pdf"], ["libreoffice"], lambda i, o: lo_handler("draw", "pdf"))
    add(["svg"], E("png jpg"), ["libreoffice", "pymupdf"], to_pdf_then("draw"))

    add(["pdf"], ["docx"], ["pdf2docx"], lambda i, o: pdf_to_docx)
    add(["pdf"], E("png jpg"), ["pymupdf"], lambda i, o: pdf_pages_handler(o), pages)
    add(["pdf"], ["txt"], ["pymupdf"], lambda i, o: pdf_to_text)

    for ins, needs in ((IMAGE_IN, ["pillow"]), (HEIF_IN, ["pillow", "heif"]), (AVIF_IN, ["pillow", "avif"])):
        add(ins, E("png jpg webp"), needs, lambda i, o: image_handler(o))
        add(ins, ["avif"], needs + ["avif"], lambda i, o: image_handler(o))
        add(ins, E("bmp gif tiff ico pdf"), needs, lambda i, o: image_handler(o))
    add(["gif"], E("mp4 webm"), ["ffmpeg"], lambda i, o: ff_video(o))

    add(AUDIO_IN, AUDIO_OUT, ["ffmpeg"], lambda i, o: ff_audio(o))
    add(VIDEO_IN, E("mp4 mkv mov webm avi gif"), ["ffmpeg"], lambda i, o: ff_video(o))
    add(VIDEO_IN, AUDIO_OUT, ["ffmpeg"], lambda i, o: ff_audio(o), "audio track only")

    add(MARKUP_IN, E("docx odt html epub rtf txt"), ["pandoc"], lambda i, o: pandoc_handler(o))
    add(MARKUP_IN, ["pdf"], ["pandoc", "libreoffice"],
        lambda i, o: chain(pandoc_handler("docx"), "docx", lo_handler("writer", "pdf")))

    add(EBOOK_IN, E("epub mobi azw3 pdf docx txt"), ["calibre"], lambda i, o: calibre_handler(o))
    add(["epub"], E("docx html md txt"), ["pandoc"], lambda i, o: pandoc_handler(o))  # fallback without calibre


build_routes()

GROUPS = [
    ("Documents", WRITER_IN), ("Spreadsheets", CALC_IN), ("Presentations", IMPRESS_IN),
    ("Publisher, Visio, drawings", DRAW_IN + ["svg"]), ("PDF", ["pdf"]),
    ("Images", IMAGE_IN + HEIF_IN + AVIF_IN), ("Audio", AUDIO_IN), ("Video", VIDEO_IN),
    ("Markdown etc.", MARKUP_IN), ("E-books", EBOOK_IN),
]

LABELS = {
    "pdf": "PDF (.pdf)", "docx": "Word (.docx)", "doc": "Word 97-2003 (.doc)", "odt": "OpenDocument text (.odt)",
    "rtf": "Rich text (.rtf)", "txt": "Plain text (.txt)", "html": "Web page (.html)", "epub": "EPUB e-book (.epub)",
    "md": "Markdown (.md)", "xlsx": "Excel (.xlsx)", "xls": "Excel 97-2003 (.xls)",
    "ods": "OpenDocument spreadsheet (.ods)", "csv": "CSV, first sheet (.csv)", "pptx": "PowerPoint (.pptx)",
    "ppt": "PowerPoint 97-2003 (.ppt)", "odp": "OpenDocument slides (.odp)",
    "odg": "Editable drawing for LibreOffice (.odg)", "png": "PNG image (.png)", "jpg": "JPEG image (.jpg)",
    "webp": "WebP image (.webp)", "avif": "AVIF image (.avif)", "bmp": "Bitmap (.bmp)", "gif": "GIF (.gif)",
    "tiff": "TIFF image (.tiff)", "ico": "Icon (.ico)", "mp3": "MP3 audio (.mp3)", "wav": "WAV audio (.wav)",
    "flac": "FLAC lossless audio (.flac)", "ogg": "Ogg Vorbis audio (.ogg)", "m4a": "AAC audio (.m4a)",
    "opus": "Opus audio (.opus)", "mp4": "MP4 video (.mp4)", "mkv": "MKV video (.mkv)", "mov": "QuickTime video (.mov)",
    "webm": "WebM video (.webm)", "avi": "AVI video (.avi)", "mobi": "Kindle MOBI (.mobi)", "azw3": "Kindle AZW3 (.azw3)",
}


def ext_of(path):
    return Path(path).suffix.lower().lstrip(".")


def missing(route, av):
    return [n for n in route.needs if not av.get(n)]


def pick_route(in_ext, out_ext, av):
    for route in ROUTES.get(in_ext, {}).get(out_ext, []):
        if not missing(route, av):
            return route
    return None


def targets_for(in_ext, av):
    return [o for o, routes in ROUTES.get(in_ext, {}).items() if any(not missing(r, av) for r in routes)]


def why_unavailable(in_ext, av):
    if in_ext not in ROUTES:
        return "Unsupported file type"
    # Each route needs a set of engines; any one complete set is enough.
    options = {frozenset(missing(r, av)) for routes in ROUTES[in_ext].values() for r in routes}
    smallest = sorted((o for o in options if o and not any(other < o for other in options)),
                      key=lambda o: (len(o), sorted(o)))
    return "Needs " + " or ".join(" + ".join(NICE[n] for n in sorted(o)) for o in smallest)


PIP_PACKAGE = {"pillow": "pillow", "heif": "pillow-heif", "avif": "pillow", "pymupdf": "pymupdf",
               "pdf2docx": "pdf2docx"}


def missing_pip_packages(av, need_dnd):
    pkgs = []
    for key, pkg in PIP_PACKAGE.items():
        if not av[key] and pkg not in pkgs:
            pkgs.append(pkg)
    if need_dnd:
        pkgs.append("tkinterdnd2")
    return pkgs


def python_for_pip():
    """The exact Python running this script (console version on Windows)."""
    exe = sys.executable or "python"
    if IS_WIN and os.path.basename(exe).lower() == "pythonw.exe":
        console = os.path.join(os.path.dirname(exe), "python.exe")
        if os.path.isfile(console):
            exe = console
    return exe


def pip_command_text(pkgs):
    exe = python_for_pip()
    if " " in exe:
        exe = (f'& "{exe}"' if IS_WIN else f'"{exe}"')  # "&" lets PowerShell run a quoted path
    return f"{exe} -m pip install --upgrade {' '.join(pkgs)}"


def is_image(path):
    e = ext_of(path)
    return e in IMAGE_IN or e in HEIF_IN or e in AVIF_IN


def convert_file(src, out_ext, ctx, out_dir=None):
    src = Path(src)
    in_ext = ext_of(src)
    out_ext = canon(out_ext)
    if not src.is_file():
        raise ConversionError("File not found.")
    route = pick_route(in_ext, out_ext, ctx.tools.available)
    if route is None:
        if out_ext in ROUTES.get(in_ext, {}):
            need = missing(ROUTES[in_ext][out_ext][0], ctx.tools.available)
            raise ConversionError("Needs " + " + ".join(NICE[n] for n in need) + ". Install: "
                                  + "; ".join(install_hint(n) for n in need))
        raise ConversionError(f"Can't convert .{in_ext} to .{out_ext}.")
    folder = Path(out_dir) if out_dir else src.parent
    folder.mkdir(parents=True, exist_ok=True)
    dst = unique_path(folder / f"{src.stem}.{out_ext}")
    try:
        outs = route.func(src, dst, ctx)
    except (Cancelled, ConversionError):
        _remove_partial(dst)
        raise
    except Exception as e:
        _remove_partial(dst)
        raise ConversionError(f"{type(e).__name__}: {e}") from e
    outs = [p for p in outs if Path(p).exists()]
    if not outs:
        raise ConversionError("The converter finished but produced no file.")
    return outs


def merge_images_to_pdf(srcs, ctx, out_dir=None):
    srcs = [Path(s) for s in srcs]
    folder = Path(out_dir) if out_dir else srcs[0].parent
    folder.mkdir(parents=True, exist_ok=True)
    dst = unique_path(folder / f"{srcs[0].stem} (combined).pdf")
    try:
        return images_to_pdf(srcs, dst, ctx)
    except (Cancelled, ConversionError):
        _remove_partial(dst)
        raise
    except Exception as e:
        _remove_partial(dst)
        raise ConversionError(f"{type(e).__name__}: {e}") from e


def _remove_partial(dst):
    try:
        if dst.is_file():
            dst.unlink()
    except OSError:
        pass


def describe_outputs(outs):
    if len(outs) == 1:
        return outs[0].name
    return f"{len(outs)} files in {outs[0].parent.name}{os.sep}"


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------

def print_check(tools):
    av = tools.available
    paths = {"libreoffice": tools.soffice, "ffmpeg": tools.ffmpeg, "pandoc": tools.pandoc, "calibre": tools.calibre}
    print(f"{APP} engines (nothing here uses the network):\n")
    for key in ("libreoffice", "ffmpeg", "pillow", "heif", "avif", "pymupdf", "pdf2docx", "pandoc", "calibre"):
        mark = "found  " if av[key] else "missing"
        extra = paths.get(key) or ("" if av[key] else f"install: {install_hint(key)}")
        print(f"  {mark}  {NICE[key]:<22} {extra}")


def print_list(av):
    print("Supported conversions\n  * needs an engine that isn't installed (see --check)\n"
          "  + only from some of the listed input types (e.g. mp4 only from animated gif)\n")
    for title, ins in GROUPS:
        outs, sources = {}, {}
        for i in ins:
            for o in ROUTES.get(i, {}):
                outs[o] = outs.get(o, False) or pick_route(i, o, av) is not None
                sources.setdefault(o, set()).add(canon(i))
        all_ins = {canon(i) for i in ins}
        marks = {o: ("" if ok else "*") + ("" if sources[o] | {o} >= all_ins else "+") for o, ok in outs.items()}
        print(f"{title}\n  from: {' '.join(ins)}")
        print("  to:   " + " ".join(o + marks[o] for o in outs) + "\n")


def expand_args(items):
    files = []
    for item in items:
        matches = glob.glob(item) if any(c in item for c in "*?[") else [item]
        for m in sorted(matches):
            p = Path(m)
            if p.is_dir():
                files += sorted(f for f in p.iterdir() if f.is_file() and not f.name.startswith("."))
            else:
                files.append(p)
    return files


def cli(args, tools):
    av = tools.available
    if args.check:
        print_check(tools)
        return 0
    if args.list:
        print_list(av)
        return 0
    files = expand_args(args.files)
    if not files:
        print("No matching files.")
        return 1
    if not args.to:
        for f in files:
            e = ext_of(f)
            options = targets_for(e, av)
            print(f"{f.name}: can become {', '.join(options)}" if options else f"{f.name}: {why_unavailable(e, av)}")
        print("\nAdd --to FORMAT to convert, e.g. --to pdf")
        return 0
    ctx = Ctx(tools)
    target = canon(args.to)
    failures = 0
    try:
        if args.merge and target == "pdf" and all(is_image(f) for f in files):
            outs = merge_images_to_pdf(files, ctx, args.out)
            print(f"OK    {len(files)} images -> {outs[0]}")
            return 0
        for f in files:
            try:
                outs = convert_file(f, target, ctx, args.out)
                print(f"OK    {f.name} -> {outs[0] if len(outs) == 1 else describe_outputs(outs)}")
            except ConversionError as e:
                failures += 1
                print(f"FAIL  {f.name}: {e}", file=sys.stderr)
    except KeyboardInterrupt:
        ctx.cancel()
        print("\nStopped.", file=sys.stderr)
        return 130
    return 1 if failures else 0


# --------------------------------------------------------------------------
# Windows shortcuts (desktop, Start menu, taskbar pinning)
# --------------------------------------------------------------------------

# The window and its shortcuts share this ID. That way the open window groups
# under a pinned taskbar icon, and "Pin to taskbar" pins LocalConvert, not Python.
APP_ID = "LocalConvert.App"
ICON_FILE = Path(__file__).resolve().with_name("localconvert.ico")

_CLSID_SHELL_LINK = "{00021401-0000-0000-C000-000000000046}"
_IID_SHELL_LINK_W = "{000214F9-0000-0000-C000-000000000046}"
_IID_PERSIST_FILE = "{0000010B-0000-0000-C000-000000000046}"
_IID_PROPERTY_STORE = "{886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99}"
_PKEY_APP_USER_MODEL_ID = "{9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3}"


def set_windows_app_id():
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
    except Exception:
        pass


def shortcut_command():
    """(program, arguments) that open the window with no console: pythonw.exe "localconvert.pyw"."""
    exe = Path(sys.executable)
    pythonw = exe.with_name("pythonw.exe")
    return str(pythonw if pythonw.is_file() else exe), f'"{Path(__file__).resolve()}"'


def shortcut_paths():
    """Start menu and desktop locations for LocalConvert.lnk (follows OneDrive-moved desktops)."""
    import ctypes
    paths = []
    for csidl in (0x02, 0x10):  # CSIDL_PROGRAMS, CSIDL_DESKTOPDIRECTORY
        buf = ctypes.create_unicode_buffer(1024)
        if ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf) == 0 and buf.value:
            paths.append(Path(buf.value) / f"{APP}.lnk")
    return paths


class _ShellLink:
    """Just enough COM, through ctypes, to read and write a .lnk file with an app ID."""

    def __init__(self):
        import ctypes
        self.ct = ctypes
        self.ole32 = ctypes.OleDLL("ole32")
        try:
            self.ole32.CoInitialize(None)
            self.initialized = True
        except OSError:  # this thread already uses another COM mode, which works too
            self.initialized = False
        self.objs = []
        self.link = self._create()

    def _guid(self, s):
        import uuid
        return (self.ct.c_ubyte * 16).from_buffer_copy(uuid.UUID(s).bytes_le)

    def _call(self, obj, index, argtypes, *args):
        ct = self.ct
        vtable = ct.cast(obj, ct.POINTER(ct.POINTER(ct.c_void_p)))[0]
        return ct.WINFUNCTYPE(ct.HRESULT, ct.c_void_p, *argtypes)(vtable[index])(obj, *args)

    def _create(self):
        ct = self.ct
        clsid, iid, out = self._guid(_CLSID_SHELL_LINK), self._guid(_IID_SHELL_LINK_W), ct.c_void_p()
        self.ole32.CoCreateInstance(ct.byref(clsid), None, 1, ct.byref(iid), ct.byref(out))
        self.objs.append(out)
        return out

    def _query(self, iid_text):
        ct = self.ct
        iid, out = self._guid(iid_text), ct.c_void_p()
        self._call(self.link, 0, (ct.c_void_p, ct.c_void_p), ct.addressof(iid), ct.addressof(out))
        self.objs.append(out)
        return out

    def load(self, path):
        self._call(self._query(_IID_PERSIST_FILE), 5, (self.ct.c_wchar_p, self.ct.c_ulong), str(path), 0)

    def target(self):
        ct = self.ct
        path, args = ct.create_unicode_buffer(1024), ct.create_unicode_buffer(4096)
        self._call(self.link, 3, (ct.c_void_p, ct.c_int, ct.c_void_p, ct.c_ulong), ct.addressof(path), 1024, None, 0)
        self._call(self.link, 10, (ct.c_void_p, ct.c_int), ct.addressof(args), 4096)
        return path.value, args.value

    def save(self, path, program, arguments, workdir, icon, description, app_id):
        ct = self.ct
        text = (ct.c_wchar_p,)
        self._call(self.link, 20, text, program)            # SetPath
        self._call(self.link, 11, text, arguments)          # SetArguments
        self._call(self.link, 9, text, str(workdir))        # SetWorkingDirectory
        self._call(self.link, 7, text, description)         # SetDescription
        if icon:
            self._call(self.link, 17, (ct.c_wchar_p, ct.c_int), str(icon), 0)  # SetIconLocation

        class PropertyKey(ct.Structure):
            _fields_ = [("fmtid", ct.c_ubyte * 16), ("pid", ct.c_ulong)]

        class PropVariant(ct.Structure):  # VT_LPWSTR only
            _fields_ = [("vt", ct.c_ushort), ("r1", ct.c_ushort), ("r2", ct.c_ushort), ("r3", ct.c_ushort),
                        ("text", ct.c_wchar_p), ("pad", ct.c_void_p)]

        key = PropertyKey(self._guid(_PKEY_APP_USER_MODEL_ID), 5)
        value = PropVariant(31, 0, 0, 0, app_id, None)
        store = self._query(_IID_PROPERTY_STORE)
        self._call(store, 6, (ct.c_void_p, ct.c_void_p), ct.addressof(key), ct.addressof(value))  # SetValue
        self._call(store, 7, ())                                                                  # Commit
        self._call(self._query(_IID_PERSIST_FILE), 6, (ct.c_wchar_p, ct.c_int), str(path), 1)    # Save

    def close(self):
        ct = self.ct
        for obj in reversed(self.objs):
            if obj.value:
                vtable = ct.cast(obj, ct.POINTER(ct.POINTER(ct.c_void_p)))[0]
                ct.WINFUNCTYPE(ct.c_ulong, ct.c_void_p)(vtable[2])(obj)  # Release
        if self.initialized:
            self.ole32.CoUninitialize()


def shortcuts_up_to_date():
    """True if the Start menu shortcut exists and opens this copy of the app."""
    lnk = shortcut_paths()[0]
    if not lnk.is_file():
        return False
    link = _ShellLink()
    try:
        link.load(lnk)
        program, args = link.target()
    finally:
        link.close()
    want_program, want_args = shortcut_command()
    return os.path.normcase(program) == os.path.normcase(want_program) and args == want_args


def create_shortcuts(paths=None):
    program, arguments = shortcut_command()
    made = []
    for lnk in paths or shortcut_paths():
        lnk.parent.mkdir(parents=True, exist_ok=True)
        link = _ShellLink()
        try:
            link.save(lnk, program, arguments, Path(__file__).resolve().parent,
                      ICON_FILE if ICON_FILE.is_file() else None,
                      "Convert files privately, on this computer", APP_ID)
        finally:
            link.close()
        made.append(lnk)
    return made


# --------------------------------------------------------------------------
# Window
# --------------------------------------------------------------------------

def run_gui(tools):
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    if IS_WIN:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # sharp text on high-DPI screens
        except Exception:
            pass
        set_windows_app_id()  # must happen before the window exists

    dnd_type = None
    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES
        root = TkinterDnD.Tk()
        dnd_type = DND_FILES
    except Exception:
        root = tk.Tk()
    if IS_WIN and ICON_FILE.is_file():
        try:
            root.iconbitmap(default=str(ICON_FILE))
        except tk.TclError:
            pass

    class App:
        def __init__(self):
            self.av = tools.available
            self.rows = {}
            self.q = queue.Queue()
            self.ctx = None
            self.busy = False
            self.last_folder = None
            self.label_to_ext = {}

            root.title(f"{APP}  ·  private, offline file converter")
            scale = max(1.0, root.winfo_fpixels("1i") / 96.0)  # follow Windows display scaling
            px = lambda n: int(n * scale)
            root.geometry(f"{px(860)}x{px(560)}")
            root.minsize(px(680), px(440))
            root.protocol("WM_DELETE_WINDOW", self.on_close)

            main = ttk.Frame(root, padding=12)
            main.pack(fill="both", expand=True)

            top = ttk.Frame(main)
            top.pack(fill="x")
            ttk.Button(top, text="Add files…", command=self.pick_files).pack(side="left")
            ttk.Button(top, text="Remove", command=self.remove_selected).pack(side="left", padx=(6, 0))
            ttk.Button(top, text="Clear", command=self.clear).pack(side="left", padx=(6, 0))
            hint = ("Drop files or folders onto the list" if dnd_type
                    else "Tip: pip install tkinterdnd2 to drag and drop files")
            ttk.Label(top, text=hint, foreground="#777").pack(side="right")

            box = ttk.Frame(main)
            box.pack(fill="both", expand=True, pady=8)
            self.tree = ttk.Treeview(box, columns=("type", "status"), show="tree headings", selectmode="extended")
            self.tree.heading("#0", text="File")
            self.tree.heading("type", text="Type")
            self.tree.heading("status", text="Status")
            self.tree.column("#0", width=px(380), stretch=True)
            self.tree.column("type", width=px(70), anchor="center", stretch=False)
            self.tree.column("status", width=px(330), stretch=True)
            scroll = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=scroll.set)
            self.tree.pack(side="left", fill="both", expand=True)
            scroll.pack(side="right", fill="y")
            self.tree.tag_configure("bad", foreground="#a33")
            self.tree.tag_configure("good", foreground="#286")
            self.tree.bind("<Double-1>", self.show_details)
            self.tree.bind("<Delete>", lambda e: self.remove_selected())
            if dnd_type:
                for widget in (self.tree, root):
                    widget.drop_target_register(dnd_type)
                    widget.dnd_bind("<<Drop>>", self.on_drop)

            opts = ttk.Frame(main)
            opts.pack(fill="x")
            opts.columnconfigure(2, weight=1)
            ttk.Label(opts, text="Convert to:").grid(row=0, column=0, sticky="w")
            self.target = tk.StringVar()
            self.combo = ttk.Combobox(opts, textvariable=self.target, state="readonly", width=40)
            self.combo.grid(row=0, column=1, sticky="w", padx=(8, 0))
            self.combo.bind("<<ComboboxSelected>>", lambda e: self.update_merge())
            self.merge = tk.BooleanVar(value=True)
            self.merge_cb = ttk.Checkbutton(opts, text="Combine the images into one PDF", variable=self.merge)
            self.merge_cb.grid(row=0, column=2, sticky="w", padx=(12, 0))

            ttk.Label(opts, text="Save to:").grid(row=1, column=0, sticky="w", pady=(10, 0))
            dest = ttk.Frame(opts)
            dest.grid(row=1, column=1, columnspan=2, sticky="we", pady=(10, 0))
            self.dest_mode = tk.StringVar(value="same")
            ttk.Radiobutton(dest, text="Next to each original", value="same",
                            variable=self.dest_mode).pack(side="left")
            ttk.Radiobutton(dest, text="This folder:", value="folder",
                            variable=self.dest_mode).pack(side="left", padx=(14, 4))
            self.dest_dir = tk.StringVar(value=str(Path.home() / "Downloads"))
            ttk.Entry(dest, textvariable=self.dest_dir).pack(side="left", fill="x", expand=True)
            ttk.Button(dest, text="Browse…", command=self.pick_dir).pack(side="left", padx=(6, 0))

            actions = ttk.Frame(main)
            actions.pack(fill="x", pady=(12, 0))
            self.convert_btn = ttk.Button(actions, text="Convert", command=self.start)
            self.convert_btn.pack(side="left")
            self.stop_btn = ttk.Button(actions, text="Stop", command=self.stop, state="disabled")
            self.stop_btn.pack(side="left", padx=(6, 0))
            self.open_btn = ttk.Button(actions, text="Open output folder", command=self.open_folder, state="disabled")
            self.open_btn.pack(side="left", padx=(6, 0))
            self.progress = ttk.Progressbar(actions, mode="determinate")
            self.progress.pack(side="left", fill="x", expand=True, padx=(12, 0))

            self.message = tk.StringVar(value="Add files to begin. Nothing leaves this computer.")
            ttk.Label(main, textvariable=self.message).pack(fill="x", pady=(10, 0))

            foot = ttk.Frame(main)
            foot.pack(fill="x", pady=(6, 0))
            parts = []
            for key in ("libreoffice", "ffmpeg", "pillow", "pymupdf", "pdf2docx", "pandoc", "calibre"):
                parts.append(f"{NICE[key]} {'✓' if self.av[key] else '✗'}")
            ttk.Label(foot, text="Engines:  " + "   ".join(parts), foreground="#777").pack(side="left")
            if not all(self.av.values()) or not dnd_type:
                ttk.Button(foot, text="What's missing?", command=self.show_missing).pack(side="right")
            if IS_WIN:
                try:
                    needs_shortcuts = not shortcuts_up_to_date()
                except Exception:
                    needs_shortcuts = True
                if needs_shortcuts:
                    self.shortcut_btn = ttk.Button(foot, text="Add to desktop & Start menu",
                                                   command=self.add_shortcuts)
                    self.shortcut_btn.pack(side="right", padx=(0, 6))

            self.update_merge()

        def add_shortcuts(self):
            try:
                create_shortcuts()
            except Exception as e:
                messagebox.showerror(APP, f"Couldn't create the shortcuts.\n\n{e}")
                return
            self.shortcut_btn.pack_forget()
            messagebox.showinfo(APP, "LocalConvert now has an icon on your desktop and in the Start menu.\n\n"
                                     "To pin it to the taskbar: right-click the LocalConvert icon in the "
                                     "taskbar at the bottom of the screen, then click \"Pin to taskbar\".")

        # ---- file list
        def pick_files(self):
            paths = filedialog.askopenfilenames(title="Choose files to convert")
            self.add_paths(paths)

        def on_drop(self, event):
            self.add_paths(root.tk.splitlist(event.data))

        def add_paths(self, paths):
            if self.busy:
                return
            known = {row["path"] for row in self.rows.values()}
            for raw in paths:
                p = Path(raw)
                files = sorted(f for f in p.iterdir() if f.is_file() and not f.name.startswith(".")) \
                    if p.is_dir() else [p]
                for f in files:
                    try:
                        f = f.resolve()
                    except OSError:
                        pass
                    if f in known or not f.is_file():
                        continue
                    known.add(f)
                    e = ext_of(f)
                    ok = bool(targets_for(e, self.av))
                    status = "Ready" if ok else why_unavailable(e, self.av)
                    iid = self.tree.insert("", "end", text=f.name, values=(e.upper() or "?", status),
                                           tags=() if ok else ("bad",))
                    self.rows[iid] = {"path": f, "ext": e, "ok": ok, "detail": "", "outs": []}
            self.refresh_targets()

        def remove_selected(self):
            if self.busy:
                return
            for iid in self.tree.selection():
                self.tree.delete(iid)
                self.rows.pop(iid, None)
            self.refresh_targets()

        def clear(self):
            if self.busy:
                return
            self.tree.delete(*self.tree.get_children())
            self.rows.clear()
            self.refresh_targets()

        # ---- format choice
        def refresh_targets(self):
            # Offer every format at least one file can become; formats that suit
            # every file come first. Files that can't become the chosen format are skipped.
            ready = [r for r in self.rows.values() if r["ok"]]
            counts = {}
            for row in ready:
                for t in targets_for(row["ext"], self.av):
                    counts[t] = counts.get(t, 0) + 1
            order = sorted(counts, key=lambda t: -counts[t])  # stable: keeps the natural order within ties
            previous = self.current_ext()
            self.label_to_ext = {}
            for e in order:
                label = LABELS.get(e, f".{e}")
                if counts[e] < len(ready):
                    label += f"   [{counts[e]} of {len(ready)} files]"
                self.label_to_ext[label] = e
            labels = list(self.label_to_ext)
            self.combo["values"] = labels
            keep = [lab for lab, e in self.label_to_ext.items() if e == previous]
            self.target.set(keep[0] if keep else (labels[0] if labels else ""))
            if not self.rows:
                self.message.set("Add files to begin. Nothing leaves this computer.")
            else:
                skipped = len(self.rows) - len(ready)
                self.message.set(f"{len(ready)} file(s) ready" + (f", {skipped} can't be converted" if skipped else "") + ".")
            self.update_merge()

        def current_ext(self):
            return getattr(self, "label_to_ext", {}).get(self.target.get())

        def merge_applicable(self):
            ready = [r for r in self.rows.values() if r["ok"]]
            return self.current_ext() == "pdf" and len(ready) > 1 and all(is_image(r["path"]) for r in ready)

        def update_merge(self):
            if self.merge_applicable():
                self.merge_cb.grid()
            else:
                self.merge_cb.grid_remove()

        def pick_dir(self):
            d = filedialog.askdirectory(title="Save converted files to")
            if d:
                self.dest_dir.set(d)
                self.dest_mode.set("folder")

        # ---- converting
        def start(self):
            if self.busy:
                return
            ext = self.current_ext()
            jobs = [(iid, row) for iid, row in self.rows.items() if row["ok"]]
            if not jobs:
                messagebox.showinfo(APP, "Add some files first.")
                return
            if not ext:
                messagebox.showinfo(APP, "Pick a format to convert to.")
                return
            out_dir = None
            if self.dest_mode.get() == "folder":
                out_dir = Path(self.dest_dir.get()).expanduser()
                try:
                    out_dir.mkdir(parents=True, exist_ok=True)
                except OSError as e:
                    messagebox.showerror(APP, f"Can't use that folder:\n{e}")
                    return
            merge = self.merge.get() and self.merge_applicable()
            for row in self.rows.values():
                row["detail"], row["outs"] = "", []
            todo = []
            for iid, row in jobs:
                if ext in targets_for(row["ext"], self.av):
                    todo.append((iid, row))
                    self.tree.item(iid, values=(row["ext"].upper(), "Waiting"), tags=())
                else:
                    self.tree.item(iid, values=(row["ext"].upper(), f"Skipped: can't become .{ext}"), tags=())
            jobs = todo
            self.busy = True
            self.ctx = Ctx(tools)
            self.convert_btn.state(["disabled"])
            self.stop_btn.state(["!disabled"])
            self.progress.configure(maximum=max(1, len(jobs)), value=0)
            self.message.set("Converting… (LibreOffice can take a few seconds to start the first time)")
            threading.Thread(target=self.worker, args=(jobs, ext, out_dir, merge), daemon=True).start()
            root.after(100, self.poll)

        def worker(self, jobs, ext, out_dir, merge):
            ctx = self.ctx
            if merge:
                for iid, _ in jobs:
                    self.q.put(("status", iid, "Converting…"))
                try:
                    outs = merge_images_to_pdf([row["path"] for _, row in jobs], ctx, out_dir)
                    for iid, _ in jobs:
                        self.q.put(("done", iid, outs))
                except Cancelled:
                    for iid, _ in jobs:
                        self.q.put(("status", iid, "Stopped"))
                except ConversionError as e:
                    for iid, _ in jobs:
                        self.q.put(("fail", iid, str(e)))
                self.q.put(("tick", len(jobs)))
                self.q.put(("finished",))
                return
            for iid, row in jobs:
                if ctx.cancelled:
                    self.q.put(("status", iid, "Stopped"))
                    continue
                self.q.put(("status", iid, "Converting…"))
                try:
                    self.q.put(("done", iid, convert_file(row["path"], ext, ctx, out_dir)))
                except Cancelled:
                    self.q.put(("status", iid, "Stopped"))
                except ConversionError as e:
                    self.q.put(("fail", iid, str(e)))
                except Exception as e:  # never let one file kill the batch
                    self.q.put(("fail", iid, f"{type(e).__name__}: {e}"))
                self.q.put(("tick", 1))
            self.q.put(("finished",))

        def poll(self):
            finished = False
            try:
                while True:
                    msg = self.q.get_nowait()
                    kind = msg[0]
                    if kind == "status":
                        _, iid, text = msg
                        if iid in self.rows:
                            self.tree.item(iid, values=(self.rows[iid]["ext"].upper(), text), tags=())
                    elif kind == "done":
                        _, iid, outs = msg
                        if iid in self.rows:
                            self.rows[iid]["outs"] = outs
                            self.tree.item(iid, values=(self.rows[iid]["ext"].upper(),
                                                        "Done → " + describe_outputs(outs)), tags=("good",))
                            self.last_folder = outs[0].parent
                    elif kind == "fail":
                        _, iid, err = msg
                        if iid in self.rows:
                            self.rows[iid]["detail"] = err
                            first = err.splitlines()[0] if err else "Failed"
                            self.tree.item(iid, values=(self.rows[iid]["ext"].upper(),
                                                        f"Failed: {first}  (double-click)"), tags=("bad",))
                    elif kind == "tick":
                        self.progress["value"] = min(float(self.progress["maximum"]),
                                                     float(self.progress["value"]) + msg[1])
                    elif kind == "finished":
                        finished = True
            except queue.Empty:
                pass
            if finished:
                self.finish()
            else:
                root.after(100, self.poll)

        def finish(self):
            self.busy = False
            self.convert_btn.state(["!disabled"])
            self.stop_btn.state(["disabled"])
            done = sum(1 for r in self.rows.values() if r["outs"])
            failed = sum(1 for r in self.rows.values() if r["detail"])
            text = f"Finished: {done} converted"
            if failed:
                text += f", {failed} failed (double-click a red row for details)"
            if self.ctx and self.ctx.cancelled:
                text += ", stopped early"
            self.message.set(text + ".")
            if self.last_folder:
                self.open_btn.state(["!disabled"])

        def stop(self):
            if self.ctx:
                self.ctx.cancel()
                self.message.set("Stopping…")

        def on_close(self):
            if self.busy and self.ctx:
                self.ctx.cancel()
            root.destroy()

        # ---- misc
        def open_folder(self):
            if not self.last_folder:
                return
            folder = str(self.last_folder)
            try:
                if IS_WIN:
                    os.startfile(folder)
                elif IS_MAC:
                    subprocess.Popen(["open", folder])
                else:
                    subprocess.Popen(["xdg-open", folder])
            except Exception as e:
                messagebox.showerror(APP, f"Couldn't open the folder:\n{e}")

        def show_details(self, event):
            iid = self.tree.identify_row(event.y)
            row = self.rows.get(iid)
            if not row:
                return
            lines = [str(row["path"])]
            if row["outs"]:
                lines += ["", "Saved:"] + [str(p) for p in row["outs"][:10]]
                if len(row["outs"]) > 10:
                    lines.append(f"… and {len(row['outs']) - 10} more")
            if row["detail"]:
                lines += ["", row["detail"]]
            if not row["ok"]:
                lines += ["", why_unavailable(row["ext"], self.av)]
                needed = {n for routes in ROUTES.get(row["ext"], {}).values() for n in missing(routes[0], self.av)}
                lines += [f"  {install_hint(n)}" for n in sorted(needed)]
            elif not row["outs"] and not row["detail"]:
                lines += ["", "Can become: " + ", ".join(targets_for(row["ext"], self.av))]
            (messagebox.showerror if row["detail"] else messagebox.showinfo)(APP, "\n".join(lines))

        def show_missing(self):
            pkgs = missing_pip_packages(self.av, need_dnd=not dnd_type)
            programs = [k for k in ("libreoffice", "ffmpeg", "pandoc", "calibre") if not self.av[k]]
            win = tk.Toplevel(root)
            win.title(f"{APP} setup")
            win.transient(root)
            frame = ttk.Frame(win, padding=12)
            frame.pack(fill="both", expand=True)
            text = tk.Text(frame, width=92, height=18, wrap="word", relief="flat", padx=8, pady=8)
            text.pack(fill="both", expand=True)
            lines = [f"LocalConvert is running on this Python:\n  {sys.executable}\n"]
            if pkgs:
                lines += ["Python libraries missing from that Python: " + ", ".join(pkgs),
                          "Click \"Install Python libraries\", or run this in " + ("PowerShell:" if IS_WIN else "a terminal:"),
                          "  " + pip_command_text(pkgs), ""]
            if programs:
                lines.append("Programs to install" + (" (run in PowerShell):" if IS_WIN else ":"))
                lines += [f"  {install_hint(k)}    ({NICE[k]})" for k in programs]
                lines.append("")
            lines.append("Close and reopen LocalConvert after installing anything.")
            text.insert("end", "\n".join(lines) + "\n")
            text.configure(state="disabled")

            buttons = ttk.Frame(frame)
            buttons.pack(fill="x", pady=(10, 0))
            ttk.Button(buttons, text="Close", command=win.destroy).pack(side="right")
            if not pkgs:
                return

            def copy_cmd():
                root.clipboard_clear()
                root.clipboard_append(pip_command_text(pkgs))

            ttk.Button(buttons, text="Copy command", command=copy_cmd).pack(side="right", padx=(0, 6))
            install_btn = ttk.Button(buttons, text="Install Python libraries")
            install_btn.pack(side="left")
            lines_q = queue.Queue()

            def write(line):
                text.configure(state="normal")
                text.insert("end", line)
                text.see("end")
                text.configure(state="disabled")

            def run_pip():
                cmd = [python_for_pip(), "-m", "pip", "install", "--upgrade"] + pkgs
                try:
                    proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                                            stderr=subprocess.STDOUT, creationflags=NO_WINDOW)
                    for raw in proc.stdout:
                        lines_q.put(raw.decode("utf-8", "replace"))
                    lines_q.put(("end", proc.wait()))
                except Exception as e:
                    lines_q.put(f"Couldn't start pip: {e}\n")
                    lines_q.put(("end", -1))

            def pump():
                try:
                    while True:
                        item = lines_q.get_nowait()
                        if isinstance(item, tuple):
                            ok = item[1] == 0
                            write("\nDone. Close LocalConvert and open it again.\n" if ok else
                                  "\npip reported an error (see above).\n")
                            return
                        write(item)
                except queue.Empty:
                    pass
                if win.winfo_exists():
                    win.after(100, pump)

            def start_install():
                install_btn.state(["disabled"])
                write("\nInstalling (this downloads from the Python Package Index)...\n")
                threading.Thread(target=run_pip, daemon=True).start()
                win.after(100, pump)

            install_btn.configure(command=start_install)

    App()
    root.mainloop()


# --------------------------------------------------------------------------

def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="localconvert",
        description="Private, offline file converter. Run with no arguments to open the window.",
        epilog="examples:\n"
               "  localconvert flyer.pub --to pdf\n"
               "  localconvert *.heic --to jpg --out converted\n"
               "  localconvert scans/*.jpg --to pdf --merge\n"
               "  localconvert talk.mkv --to mp3",
        formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("files", nargs="*", help="files, folders or wildcards to convert")
    parser.add_argument("--to", metavar="FORMAT", help="output format, e.g. pdf, docx, jpg, mp3")
    parser.add_argument("--out", metavar="FOLDER", help="save results here (default: next to each file)")
    parser.add_argument("--merge", action="store_true", help="with --to pdf: combine all images into one PDF")
    parser.add_argument("--list", action="store_true", help="show every supported conversion")
    parser.add_argument("--check", action="store_true", help="show which engines were found")
    parser.add_argument("--shortcuts", action="store_true", help="Windows: add LocalConvert to the desktop and Start menu")
    args = parser.parse_args(argv)

    if args.shortcuts:
        if not IS_WIN:
            print("--shortcuts only works on Windows.", file=sys.stderr)
            return 1
        for lnk in create_shortcuts():
            print(f"Created {lnk}")
        return 0

    tools = Tools()
    if not (args.files or args.list or args.check):
        try:
            run_gui(tools)
            return 0
        except ImportError:
            parser.print_help()
            print("\n(The window needs tkinter. On Linux: sudo apt install python3-tk)")
            return 1
    return cli(args, tools)


if __name__ == "__main__":
    sys.exit(main())
