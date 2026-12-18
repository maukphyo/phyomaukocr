import os
import json
from pathlib import Path
import html
import os
import re
import tempfile
import threading
import time
import unicodedata
import webbrowser

import gi

from pathlib import Path
gi.require_version("Gdk", "3.0")
gi.require_version("GdkPixbuf", "2.0")
gi.require_version("Gtk", "3.0")
gi.require_version("Pango", "1.0")
from gi.repository import Gdk, GdkPixbuf, GLib, Gtk, Pango

import fitz  # PyMuPDF
import pytesseract
from docx import Document
from ebooklib import epub
from PIL import Image

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}


def parse_page_selection(spec: str, total_pages: int) -> list[int]:
    """Parses page range strings like '1-10, 15, 20-25' into 0-based sorted page indices."""
    if not spec.strip():
        return list(range(total_pages))

    pages = set()
    parts = [p.strip() for p in spec.split(",") if p.strip()]
    for part in parts:
        if "-" in part:
            bounds = part.split("-", 1)
            if len(bounds) != 2 or not bounds[0].isdigit() or not bounds[1].isdigit():
                raise ValueError(f"Invalid range format: '{part}'")
            start, end = int(bounds[0]), int(bounds[1])
            if start < 1 or end > total_pages or start > end:
                raise ValueError(f"Range '{part}' is out of bounds (1-{total_pages}).")
            for p in range(start - 1, end):
                pages.add(p)
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid page number: '{part}'")
            p = int(part)
            if p < 1 or p > total_pages:
                raise ValueError(f"Page '{p}' is out of bounds (1-{total_pages}).")
            pages.add(p - 1)

    return sorted(pages)


def format_seconds(seconds: float) -> str:
    if seconds < 0 or seconds == float("inf"):
        return "--:--"
    mins, secs = divmod(int(seconds), 60)
    hrs, mins = divmod(mins, 60)
    if hrs > 0:
        return f"{hrs:02d}:{mins:02d}:{secs:02d}"
    return f"{mins:02d}:{secs:02d}"


def _get_mupdf():
    if "pymupdf" in globals():
        return globals()["pymupdf"]
    import pymupdf as _mupdf

    return _mupdf


import json as _json
import subprocess
_RECENT_FILE = os.path.join(os.path.expanduser("~"), ".config", "phyomaukocr", "recent_books.json")





def _parse_input_paths(raw_text: str) -> list[str]:
    """Split semicolon/comma-separated paths (or single path) into clean existing file paths."""
    if not raw_text:
        return []
    parts = [p.strip().strip('"').strip("'") for p in re.split(r"[;\n]+", raw_text) if p.strip()]
    out = []
    for p in parts:
        if os.path.isfile(p):
            out.append(p)
    return out


def _pil_to_pixbuf(img: Image.Image) -> GdkPixbuf.Pixbuf:
    rgb = img.convert("RGB")
    w, h = rgb.size
    data = GLib.Bytes.new(rgb.tobytes())
    return GdkPixbuf.Pixbuf.new_from_bytes(data, GdkPixbuf.Colorspace.RGB, False, 8, w, h, w * 3)


def _render_source_page_pil(source_path: str, page_index: int, max_w: int = 480, max_h: int = 600) -> Image.Image | None:
    if not source_path or not os.path.isfile(source_path):
        return None
    ext = os.path.splitext(source_path)[1].lower()
    if ext == ".pdf":
        with _get_mupdf().open(source_path) as doc:
            if page_index < 0 or page_index >= len(doc):
                return None
            page = doc[page_index]
            rect = page.rect
            scale = min(max_w / max(rect.width, 1.0), max_h / max(rect.height, 1.0), 2.5)
            mat = _get_mupdf().Matrix(max(scale, 0.2), max(scale, 0.2))
            pix = page.get_pixmap(matrix=mat, colorspace=_get_mupdf().csRGB, alpha=False)
            return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    if ext in IMAGE_EXTS:
        with Image.open(source_path) as im:
            rgb = im.convert("RGB")
            rgb.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
            return rgb.copy()
    return None



_RECENT_FILE = os.path.expanduser("~/.config/phyomaukocr/recent_books.json")










_RECENT_FILE = os.path.expanduser("~/.config/phyomaukocr/recent_books.json")

def _pdflah_proj_dir(source_path):
    p = Path(os.path.abspath((source_path or "").strip()))
    parent = p.parent if p.parent.exists() else Path(os.path.expanduser("~/.local/share/phyomaukocr/projects"))
    stem = p.stem or "project"
    return parent / f"{stem}.ocrproj"

def _save_page_to_proj_dir(source_path, page_num, text_val):
    import html as _html
    if not (source_path or "").strip():
        return
    pdir = _pdflah_proj_dir(source_path)
    pages_dir = pdir / "pages"
    assets_dir = pdir / "assets"
    cache_dir = pdir / "cache"
    pages_dir.mkdir(parents=True, exist_ok=True)
    assets_dir.mkdir(parents=True, exist_ok=True)
    cache_dir.mkdir(parents=True, exist_ok=True)

    pno = max(1, int(page_num))
    stem = f"{pno:04d}"
    escaped = _html.escape(text_val or "").replace("\n", "<br>\n")
    html_doc = f"<!DOCTYPE html>\n<html><body>\n<p>{escaped}</p>\n</body></html>\n"
    (pages_dir / f"{stem}.html").write_text(html_doc, encoding="utf-8")
    if not (pages_dir / f"{stem}.raw.html").exists():
        (pages_dir / f"{stem}.raw.html").write_text(html_doc, encoding="utf-8")
    blocks = [{"label": "Text", "bbox": [0.0, 0.0, 1000.0, 1000.0], "html": f"<p>{escaped}</p>", "order": 0, "text": text_val or ""}]
    (pages_dir / f"{stem}.blocks.json").write_text(json.dumps(blocks, indent=2, ensure_ascii=False), encoding="utf-8")

    proj_file = pdir / "project.json"
    meta = {}
    if proj_file.exists():
        try:
            meta = json.loads(proj_file.read_text(encoding="utf-8"))
        except Exception:
            meta = {}
    if not isinstance(meta, dict):
        meta = {}
    pages_meta = meta.get("pages") if isinstance(meta.get("pages"), dict) else {}
    pages_meta[str(pno)] = {
        "edited": True,
        "chars": len(text_val or ""),
        "html": f"pages/{stem}.html",
        "raw_html": f"pages/{stem}.raw.html",
        "blocks": f"pages/{stem}.blocks.json",
    }
    meta["format"] = "phyomaukocr.pdflah.v1"
    meta["source_pdf"] = os.path.abspath(source_path)
    meta["pages"] = pages_meta
    proj_file.write_text(json.dumps(meta, indent=2, ensure_ascii=False), encoding="utf-8")

def _load_pages_from_proj_dir(source_path):
    import html as _html
    import re as _re
    out = {}
    if not (source_path or "").strip():
        return out
    pdir = _pdflah_proj_dir(source_path)
    pages_dir = pdir / "pages"
    if not pages_dir.is_dir():
        return out
    for blk in sorted(pages_dir.glob("*.blocks.json")):
        try:
            pg = int(blk.stem.split(".")[0])
            obj = json.loads(blk.read_text(encoding="utf-8"))
            if isinstance(obj, list):
                parts = []
                for b in obj:
                    if isinstance(b, dict):
                        if b.get("text"):
                            parts.append(str(b["text"]))
                        elif b.get("html"):
                            h = str(b["html"]).replace("<br>\n", "\n").replace("<br/>\n", "\n").replace("<br>", "\n")
                            parts.append(_html.unescape(_re.sub(r"<[^>]+>", "", h)).strip())
                if parts:
                    out[pg] = "\n\n".join(parts)
            elif isinstance(obj, dict) and "text" in obj:
                out[pg] = str(obj["text"])
        except Exception:
            pass
    for hf in sorted(pages_dir.glob("*.html")):
        if hf.name.endswith(".raw.html"):
            continue
        try:
            pg = int(hf.stem)
            if pg not in out:
                raw_txt = hf.read_text(encoding="utf-8", errors="replace")
                raw_txt = raw_txt.replace("<br>\n", "\n").replace("<br/>\n", "\n").replace("<br>", "\n")
                out[pg] = _html.unescape(_re.sub(r"<[^>]+>", "", raw_txt)).strip()
        except Exception:
            pass
    return out

def _load_recent_books():
    if not os.path.exists(_RECENT_FILE):
        return []
    try:
        data = json.loads(Path(_RECENT_FILE).read_text(encoding="utf-8"))
        if not isinstance(data, list):
            return []
        cleaned = []
        seen = set()
        for row in data:
            if isinstance(row, dict) and (row.get("path") or "").strip():
                pth = row["path"].strip()
                key = os.path.abspath(pth)
                if key not in seen:
                    seen.add(key)
                    cleaned.append({
                        "path": pth,
                        "lang": row.get("lang") or "mya2",
                        "dpi": int(row.get("dpi") or 250),
                        "page_range": row.get("page_range") or "",
                    })
        return cleaned[:25]
    except Exception:
        return []

def _write_recent_books(items):
    os.makedirs(os.path.dirname(_RECENT_FILE), exist_ok=True)
    Path(_RECENT_FILE).write_text(json.dumps(items[:25], indent=2, ensure_ascii=False), encoding="utf-8")

def _save_recent_book(path_str, lang="", dpi=250, page_range=""):
    raw = (path_str or "").strip()
    if not raw:
        return
    target = os.path.abspath(raw)
    items = [x for x in _load_recent_books() if os.path.abspath((x.get("path") or "").strip()) != target]
    items.insert(0, {"path": raw, "lang": lang or "mya2", "dpi": int(dpi or 250), "page_range": page_range or ""})
    _write_recent_books(items)

def _remove_recent_book(path_str):
    raw = (path_str or "").strip()
    if not raw:
        return
    target = os.path.abspath(raw)
    items = [
        x for x in _load_recent_books()
        if (x.get("path") or "").strip() != raw and os.path.abspath((x.get("path") or "").strip()) != target
    ]
    _write_recent_books(items)

def _clear_recent_books():
    _write_recent_books([])


def _confirm_yes_no(parent, title, message):
    dlg = Gtk.MessageDialog(
        transient_for=parent if isinstance(parent, Gtk.Window) else None,
        modal=True,
        destroy_with_parent=True,
        message_type=Gtk.MessageType.QUESTION,
        buttons=Gtk.ButtonsType.NONE,
        text=title,
    )
    dlg.format_secondary_text(message)
    dlg.add_button("No", Gtk.ResponseType.NO)
    dlg.add_button("Yes", Gtk.ResponseType.YES)
    dlg.set_default_response(Gtk.ResponseType.NO)
    resp = dlg.run()
    dlg.destroy()
    return resp == Gtk.ResponseType.YES


_SURYA_MODEL_PATH = "/run/media/lubhonemauk/all_os/test/ocr_models/surya-ocr-burmese-Q8_0.gguf"
_SURYA_MMPROJ_PATH = "/run/media/lubhonemauk/all_os/test/ocr_models/surya-ocr-burmese-mmproj-F16.gguf"
_MTMD_CLI_BIN = "/home/lubhonemauk/llama.cpp/build/bin/llama-mtmd-cli"

def _is_pali_lang(lang_code: str) -> bool:
    return (lang_code or "").strip().lower() in ("surya-pali", "pali", "pi", "surya")

def _run_surya_pali_ocr(pil_img, prompt: str = "Transcribe the Pali text in Myanmar script accurately.") -> str:
    import tempfile, unicodedata
    if not os.path.exists(_MTMD_CLI_BIN):
        raise RuntimeError(f"llama-mtmd-cli not found at {_MTMD_CLI_BIN}")
    if not os.path.exists(_SURYA_MODEL_PATH):
        raise RuntimeError(f"Surya GGUF model not found at {_SURYA_MODEL_PATH}")
    if not os.path.exists(_SURYA_MMPROJ_PATH):
        raise RuntimeError(f"Surya mmproj not found at {_SURYA_MMPROJ_PATH}")

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
        tmp_img = tf.name
    try:
        pil_img.convert("RGB").save(tmp_img, format="PNG")
        cmd = [
            _MTMD_CLI_BIN,
            "-m", _SURYA_MODEL_PATH,
            "--mmproj", _SURYA_MMPROJ_PATH,
            "--image", tmp_img,
            "-p", prompt,
            ]
        res = subprocess.run(cmd, stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=300)
        if res.returncode != 0:
            raise RuntimeError((res.stderr or res.stdout or "llama-mtmd-cli failed").strip())
        cleaned = (res.stdout or "").strip()
        return unicodedata.normalize("NFC", cleaned)
    finally:
        if os.path.exists(tmp_img):
            try:
                os.remove(tmp_img)
            except Exception:
                pass

class PageInspectorWindow(Gtk.Window):
    def __init__(
        self,
        parent,
        source_paths: list,
        page_texts: dict,
        on_text_saved=None,
        start_page: int = 0,
        lang: str = "mya2",
        tessdata_dir: str = "",
    ):
        super().__init__(type=Gtk.WindowType.TOPLEVEL)
        self.set_title("phyomaukocr - Page Inspector (GTK3 / Pango)")
        self.set_default_size(980, 600)
        self.set_size_request(520, 360)
        self.set_resizable(True)
        self.set_type_hint(Gdk.WindowTypeHint.NORMAL)

        self.source_paths = source_paths or []
        self.page_texts = page_texts if isinstance(page_texts, dict) else {}
        self.on_text_saved = on_text_saved
        self.lang = lang or "mya2"
        self.tessdata_dir = tessdata_dir or ""

        self.pages: list[tuple[str, int, int]] = []
        g_num = 1
        for fpath in self.source_paths:
            ext = os.path.splitext(fpath)[1].lower()
            if ext == ".pdf":
                with _get_mupdf().open(fpath) as d:
                    for p_idx in range(len(d)):
                        self.pages.append((fpath, p_idx, g_num))
                        g_num += 1
            elif ext in IMAGE_EXTS:
                self.pages.append((fpath, 0, g_num))
                g_num += 1

        self.cur_idx = max(0, min(start_page, max(len(self.pages) - 1, 0)))
        self._page_img_widgets = []
        self._page_boxes = []
        self._syncing_scroll = False
        self._apply_mm_css()
        self._build_ui()
        self._populate_pages_stream()
        self.load_page(self.cur_idx)
        self.show_all()

    def _apply_mm_css(self):
        provider = Gtk.CssProvider()
        css = b"""
        textview.mm-view text {
            font-family: "Myanmar3", "Noto Sans Myanmar", sans-serif;
            font-size: 15pt;
            background-color: #181825;
            color: #f8f8f2;
        }
        textview.mm-view {
            background-color: #181825;
            color: #f8f8f2;
        }
        """
        provider.load_from_data(css)
        screen = Gdk.Screen.get_default()
        if screen is not None:
            Gtk.StyleContext.add_provider_for_screen(
                screen, provider, Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION
            )

    def _build_ui(self):
        vbox = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        vbox.set_border_width(12)
        self.add(vbox)

        top_bar = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        vbox.pack_start(top_bar, False, False, 0)

        self.prev_btn = Gtk.Button(label="<- Prev")
        self.prev_btn.connect("clicked", lambda _b: self.prev_page())
        top_bar.pack_start(self.prev_btn, False, False, 0)

        self.next_btn = Gtk.Button(label="Next ->")
        self.next_btn.connect("clicked", lambda _b: self.next_page())
        top_bar.pack_start(self.next_btn, False, False, 0)

        self.page_lbl = Gtk.Label(label="Page 0/0")
        self.page_lbl.set_xalign(0.0)
        top_bar.pack_start(self.page_lbl, True, True, 8)

        btn_shaped = Gtk.Button(label="HTML View")
        btn_shaped.connect("clicked", lambda _b: self.open_shaped_browser_view())
        top_bar.pack_end(btn_shaped, False, False, 0)

        btn_ocr = Gtk.Button(label="Run OCR on Page")
        btn_ocr.connect("clicked", lambda _b: self.run_ocr_current_page())
        top_bar.pack_end(btn_ocr, False, False, 0)

        btn_pdf_layer = Gtk.Button(label="PDF Text Layer")
        btn_pdf_layer.connect("clicked", lambda _b: self.load_pdf_text_layer())
        top_bar.pack_end(btn_pdf_layer, False, False, 0)

        paned = Gtk.Paned(orientation=Gtk.Orientation.HORIZONTAL)
        vbox.pack_start(paned, True, True, 0)

        # Left pane: Original image / PDF render
        left_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
        left_box.set_border_width(4)
        left_lbl = Gtk.Label(label="Original Image / PDF Page")
        left_lbl.set_xalign(0.0)
        left_box.pack_start(left_lbl, False, False, 0)

        self.img_scroll = Gtk.ScrolledWindow()
        self.img_scroll.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        self.pages_stream_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=12)
        self.pages_stream_box.set_border_width(6)
        self.img_scroll.add(self.pages_stream_box)
        self.img_scroll.get_vadjustment().connect("value-changed", self._on_pages_scrolled)
        left_box.pack_start(self.img_scroll, True, True, 0)
        paned.pack1(left_box, resize=True, shrink=False)

        # Right pane: Notebook with Read (Shaped Pango) & Edit (Shaped Pango)
        right_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=6)
        right_box.set_border_width(4)

        self.notebook = Gtk.Notebook()
        right_box.pack_start(self.notebook, True, True, 0)

        read_scroll = Gtk.ScrolledWindow()
        read_scroll.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        read_scroll.set_size_request(120, 120)
        self.read_view = Gtk.TextView()
        self.read_view.set_editable(False)
        self.read_view.set_cursor_visible(False)
        self.read_view.set_wrap_mode(Gtk.WrapMode.WORD_CHAR)
        self.read_view.get_style_context().add_class("mm-view")
        read_scroll.add(self.read_view)
        self.notebook.append_page(read_scroll, Gtk.Label(label="Read View (Myanmar3)"))

        edit_scroll = Gtk.ScrolledWindow()
        edit_scroll.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        edit_scroll.set_size_request(120, 120)
        self.edit_view = Gtk.TextView()
        self.edit_view.set_editable(True)
        self.edit_view.set_cursor_visible(True)
        self.edit_view.set_wrap_mode(Gtk.WrapMode.WORD_CHAR)
        self.edit_view.get_style_context().add_class("mm-view")
        edit_scroll.add(self.edit_view)
        self.notebook.append_page(edit_scroll, Gtk.Label(label="Edit Text (Myanmar3)"))

        bottom_bar = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        right_box.pack_start(bottom_bar, False, False, 0)

        self.status_lbl = Gtk.Label(label="")
        self.status_lbl.set_xalign(0.0)
        bottom_bar.pack_start(self.status_lbl, True, True, 0)

        save_btn = Gtk.Button(label="Save Page Edit")
        save_btn.connect("clicked", lambda _b: self.save_edit())
        bottom_bar.pack_end(save_btn, False, False, 0)

        paned.pack2(right_box, resize=True, shrink=False)
        paned.set_position(480)

    @staticmethod
    def _normalize_mm(text: str) -> str:
        norm = unicodedata.normalize("NFC", text or "").replace("\r\n", "\n").replace("\r", "\n")
        raw_lines = [ln.strip() for ln in norm.splitlines()]
        paragraphs = []
        buf = ""
        for ln in raw_lines:
            if not ln:
                if buf:
                    paragraphs.append(buf)
                    buf = ""
                continue
            if not buf:
                buf = ln
                continue
            if re.search(r"[\u1000-\u109F\uAA60-\uAA7F]$", buf) and re.match(r"^[\u1000-\u109F\uAA60-\uAA7F]", ln):
                buf = buf + ln
            else:
                buf = buf + " " + ln
        if buf:
            paragraphs.append(buf)
        joined = "\n\n".join(paragraphs)
        joined = re.sub(r"(?<=[\u1000-\u109F\uAA60-\uAA7F])[ \t]+(?=[\u1000-\u109F\uAA60-\uAA7F])", "", joined)
        return joined.strip()
    def _get_view_text(self, tv: Gtk.TextView) -> str:
        buf = tv.get_buffer()
        start, end = buf.get_bounds()
        raw = buf.get_text(start, end, True) or ""
        if getattr(self, "edit_view", None) is tv:
            norm = unicodedata.normalize("NFC", raw).replace("\r\n", "\n").replace("\r", "\n")
            lines_out = [ln.strip() for ln in norm.split("\n")]
            joined = "\n".join(lines_out)
            cur_lang = (getattr(self, "lang", "") or "").strip().lower()
            if cur_lang != "eng":
                joined = re.sub(
                    r"(?<=[\u1000-\u109F\uAA60-\uAA7F])[ \t]+(?=[\u1000-\u109F\uAA60-\uAA7F])",
                    "",
                    joined,
                )
            return joined
        return self._normalize_mm(raw)

    def _set_view_text(self, tv: Gtk.TextView, txt: str):
        buf = tv.get_buffer()
        buf.set_text(txt or "")

    def _extract_pdf_layer(self, fpath: str, p_idx: int) -> str:
        if not fpath or os.path.splitext(fpath)[1].lower() != ".pdf":
            return ""
        try:
            with _get_mupdf().open(fpath) as d:
                if 0 <= p_idx < len(d):
                    return self._normalize_mm(d[p_idx].get_text("text"))
        except Exception:
            return ""
        return ""

    def _current_text(self, g_num: int, fpath: str, p_idx: int) -> str:
        if g_num in self.page_texts and self.page_texts[g_num].strip():
            raw = self.page_texts[g_num]
            norm = unicodedata.normalize("NFC", raw).replace("\r\n", "\n").replace("\r", "\n")
            lines_out = [ln.strip() for ln in norm.split("\n")]
            joined = "\n".join(lines_out)
            cur_lang = (getattr(self, "lang", "") or "").strip().lower()
            if cur_lang != "eng":
                joined = re.sub(
                    r"(?<=[\u1000-\u109F\uAA60-\uAA7F])[ \t]+(?=[\u1000-\u109F\uAA60-\uAA7F])",
                    "",
                    joined,
                )
            return joined
        return self._extract_pdf_layer(fpath, p_idx)


    def load_pdf_text_layer(self):
        if not _confirm_yes_no(
            self,
            "Restore PDF Text Layer?",
            "Loading the PDF text layer will replace the current page text and may overwrite your edits. Continue?",
        ):
            return
        if not self.pages:
            return
        fpath, p_idx, g_num = self.pages[self.cur_idx]
        txt = self._extract_pdf_layer(fpath, p_idx)
        self._set_view_text(self.edit_view, txt)
        self._set_view_text(self.read_view, txt)
        self.status_lbl.set_text(f"Loaded PDF text layer ({len(txt)} chars) on Page {g_num}.")

    def _populate_pages_stream(self):
        for child in list(self.pages_stream_box.get_children()):
            self.pages_stream_box.remove(child)
        self._page_img_widgets = []
        self._page_boxes = []
        for fpath, p_idx, g_num in self.pages:
            pbox = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
            plbl = Gtk.Label(label=f"Page {g_num}/{len(self.pages)} — {os.path.basename(fpath)} (p.{p_idx + 1})")
            plbl.set_xalign(0.0)
            pbox.pack_start(plbl, False, False, 0)
            img_w = Gtk.Image()
            pil_img = _render_source_page_pil(fpath, p_idx, max_w=460, max_h=620)
            if pil_img is not None:
                img_w.set_from_pixbuf(_pil_to_pixbuf(pil_img))
            pbox.pack_start(img_w, False, False, 0)
            self.pages_stream_box.pack_start(pbox, False, False, 0)
            self._page_img_widgets.append(img_w)
            self._page_boxes.append(pbox)
        self.pages_stream_box.show_all()

    def _on_pages_scrolled(self, adj):
        if self._syncing_scroll or not self._page_boxes:
            return
        alloc = self.img_scroll.get_allocation()
        max_val = max(0.0, adj.get_upper() - adj.get_page_size())
        if max_val > 0.0 and adj.get_value() >= max_val - 8.0:
            chosen = len(self._page_boxes) - 1
        else:
            focus_y = adj.get_value() + max(120.0, alloc.height * 0.35)
            chosen = 0
            for idx, pbox in enumerate(self._page_boxes):
                p_alloc = pbox.get_allocation()
                if p_alloc.height > 0 and p_alloc.y <= focus_y:
                    chosen = idx
        if chosen != self.cur_idx:
            self.cur_idx = chosen
            fpath, p_idx, g_num = self.pages[self.cur_idx]
            self.page_lbl.set_text(f"Page {g_num}/{len(self.pages)} — {os.path.basename(fpath)} (p.{p_idx + 1})")
            self.prev_btn.set_sensitive(self.cur_idx > 0)
            self.next_btn.set_sensitive(self.cur_idx < len(self.pages) - 1)
            txt = self._current_text(g_num, fpath, p_idx)
            self._set_view_text(self.edit_view, txt)
            self._set_view_text(self.read_view, txt)
            self.status_lbl.set_text(f"Loaded text ({len(txt)} chars).")


    def _scroll_to_page_idx(self, idx: int):
        if idx < 0 or idx >= len(self._page_boxes):
            return
        pbox = self._page_boxes[idx]
        p_alloc = pbox.get_allocation()
        adj = self.img_scroll.get_vadjustment()
        self._syncing_scroll = True
        try:
            target = max(adj.get_lower(), min(float(p_alloc.y), max(adj.get_lower(), adj.get_upper() - adj.get_page_size())))
            adj.set_value(target)
        finally:
            GLib.timeout_add(60, lambda: setattr(self, "_syncing_scroll", False) or False)

    def load_page(self, idx: int):
        if not self.pages:
            self.page_lbl.set_text("No pages loaded.")
            return
        self.cur_idx = max(0, min(idx, len(self.pages) - 1))
        fpath, p_idx, g_num = self.pages[self.cur_idx]
        self.page_lbl.set_text(f"Page {g_num}/{len(self.pages)} — {os.path.basename(fpath)} (p.{p_idx + 1})")
        self.prev_btn.set_sensitive(self.cur_idx > 0)
        self.next_btn.set_sensitive(self.cur_idx < len(self.pages) - 1)

        self._scroll_to_page_idx(self.cur_idx)

        txt = self._current_text(g_num, fpath, p_idx)
        self._set_view_text(self.edit_view, txt)
        self._set_view_text(self.read_view, txt)
        self.status_lbl.set_text(f"Loaded text ({len(txt)} chars).")

    def run_ocr_current_page(self):
        if not self.pages:
            return
        if getattr(self, "_ocr_running", False):
            self.status_lbl.set_text("OCR is already running...")
            return

        fpath, p_idx, g_num = self.pages[self.cur_idx]
        cur_lang = getattr(self, "lang", "") or "mya2"
        tess_dir = getattr(self, "tessdata_dir", "") or ""
        self._ocr_running = True
        self.status_lbl.set_text(f"Running OCR ({cur_lang}) on Page {g_num}...")

        def _worker():
            try:
                if tess_dir and os.path.isdir(tess_dir):
                    os.environ["TESSDATA_PREFIX"] = tess_dir
                    tess_cfg = f'--tessdata-dir "{tess_dir}"'
                else:
                    tess_cfg = ""

                ext = os.path.splitext(fpath)[1].lower()
                if ext == ".pdf":
                    with _get_mupdf().open(fpath) as d:
                        pix = d[p_idx].get_pixmap(dpi=250, colorspace=_get_mupdf().csRGB, alpha=False)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                else:
                    with Image.open(fpath) as im:
                        img = im.convert("RGB")

                if _is_pali_lang(cur_lang):
                    txt = self._normalize_mm(_run_surya_pali_ocr(img))
                else:
                    txt = self._normalize_mm(pytesseract.image_to_string(img, lang=cur_lang, config=tess_cfg))

                def _on_success():
                    self._ocr_running = False
                    self._set_view_text(self.edit_view, txt)
                    self._set_view_text(self.read_view, txt)
                    self.status_lbl.set_text(f"OCR complete ({len(txt)} chars) on Page {g_num}.")
                    return False

                GLib.idle_add(_on_success)
            except Exception as exc:
                err_msg = f"OCR error: {exc}"

                def _on_error():
                    self._ocr_running = False
                    self.status_lbl.set_text(err_msg)
                    return False

                GLib.idle_add(_on_error)

        threading.Thread(target=_worker, daemon=True).start()

    def save_edit(self):
        if not self.pages:
            return
        _fpath, _p_idx, g_num = self.pages[self.cur_idx]
        edited = self._get_view_text(self.edit_view)
        self.page_texts[g_num] = edited
        self._set_view_text(self.edit_view, edited)
        self._set_view_text(self.read_view, edited)
        if callable(self.on_text_saved):
            self.on_text_saved(g_num, edited)
        self.status_lbl.set_text(f"Saved text for Page {g_num}.")

    def open_shaped_browser_view(self):
        if not self.pages:
            return
        fpath, p_idx, g_num = self.pages[self.cur_idx]
        txt = self._get_view_text(self.edit_view) or self._current_text(g_num, fpath, p_idx)
        paragraphs_html = "\n".join(
            f"<p>{html.escape(par).replace(chr(10), '<br>')}</p>" for par in txt.split("\n\n") if par.strip()
        ) or "<p><em>No text on this page yet.</em></p>"

        doc_html = f"""<!doctype html>
<html lang="my">
<head>
<meta charset="utf-8">
<title>Page {g_num} — {html.escape(os.path.basename(fpath))}</title>
<style>
  body {{
    background: #181825;
    color: #f8f8f2;
    font-family: "Myanmar3", "Noto Sans Myanmar", sans-serif;
    font-size: 20px;
    line-height: 1.9;
    max-width: 900px;
    margin: 32px auto;
    padding: 0 20px;
  }}
  p {{ margin-bottom: 1.1em; }}
</style>
</head>
<body>
{paragraphs_html}
</body>
</html>
"""
        with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tf:
            tf.write(doc_html)
            html_path = tf.name
        webbrowser.open(f"file://{html_path}")

    def prev_page(self):
        self.load_page(self.cur_idx - 1)

    def next_page(self):
        self.load_page(self.cur_idx + 1)

    def _remove_recent_item(self, path_str):
        _remove_recent_book(path_str)
        if hasattr(self, "log"):
            self.log(f"$ remove recent '{path_str}'")
        self._rebuild_recent_cards()

    def _clear_all_recent(self):
        _clear_recent_books()
        if hasattr(self, "log"):
            self.log("$ clear all recent projects")
        self._rebuild_recent_cards()

    def _apply_recent_item(self, it):
        if not it:
            return
        path_val = (it.get("path") or "").strip()
        if path_val and hasattr(self, "pdf_entry"):
            self.pdf_entry.set_text(path_val)
            if not hasattr(self, "inspected_texts") or not isinstance(self.inspected_texts, dict):
                self.inspected_texts = {}
            self.inspected_texts.update(_load_pages_from_proj_dir(path_val))
        if it.get("lang") and hasattr(self, "lang_combo") and hasattr(self.lang_combo, "get_model"):
            model = self.lang_combo.get_model()
            if model is not None:
                for idx, row in enumerate(model):
                    if row[0] == it["lang"]:
                        self.lang_combo.append_text("surya-pali")
                        self.lang_combo.append_text("eng")
                        self.lang_combo.set_active(idx)
                        break
        if it.get("dpi") and hasattr(self, "dpi_spin"):
            try:
                self.dpi_spin.set_value(int(it["dpi"]))
            except Exception:
                pass
        if it.get("page_range") is not None and hasattr(self, "range_entry"):
            self.range_entry.set_text(it.get("page_range", "") or "")
        if hasattr(self, "log"):
            self.log(f"$ open recent '{path_val}'")

    def _rebuild_recent_cards(self):
        if not hasattr(self, "recent_cards_box") or self.recent_cards_box is None:
            return
        for child in list(self.recent_cards_box.get_children()):
            self.recent_cards_box.remove(child)
        items = _load_recent_books()[:8]
        if not items:
            empty_lbl = Gtk.Label(label="No recent projects yet.", xalign=0.0)
            self.recent_cards_box.pack_start(empty_lbl, False, False, 4)
        else:
            for it in items:
                full_path = (it.get("path") or "").strip()
                title = os.path.basename(full_path) or full_path
                meta = f"{it.get('lang') or 'mya2'} · {it.get('dpi', 250)} DPI"
                if it.get("page_range"):
                    meta += f" · pages {it['page_range']}"

                card_wrap = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=2)
                card = Gtk.Button()
                card.set_tooltip_text(full_path)
                card_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=2)
                card_box.set_border_width(6)
                t_lbl = Gtk.Label(label=title, xalign=0.0)
                t_lbl.set_ellipsize(3)
                t_lbl.set_max_width_chars(24)
                m_lbl = Gtk.Label(label=meta, xalign=0.0)
                p_lbl = Gtk.Label(label=full_path, xalign=0.0)
                p_lbl.set_ellipsize(1)
                p_lbl.set_max_width_chars(24)
                card_box.pack_start(t_lbl, False, False, 0)
                card_box.pack_start(m_lbl, False, False, 0)
                card_box.pack_start(p_lbl, False, False, 0)
                card.add(card_box)
                card.connect("clicked", lambda _b, item=it: self._apply_recent_item(item))

                dots_btn = Gtk.Button(label="...")
                dots_btn.set_tooltip_text("Recent project options")
                dots_btn.set_relief(Gtk.ReliefStyle.NONE)

                def _on_dots_clicked(btn, target_path=full_path):
                    pop = Gtk.Popover.new(btn)
                    btn._pop = pop
                    pop_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
                    pop_box.set_border_width(6)

                    rm_btn = Gtk.Button(label="Remove this recent")
                    rm_btn.connect("clicked", lambda _b, pth=target_path, pv=pop: (pv.popdown(), self._remove_recent_item(pth)))

                    clr_btn = Gtk.Button(label="Clear all recents")
                    clr_btn.connect("clicked", lambda _b, pv=pop: (pv.popdown(), self._clear_all_recent()))

                    pop_box.pack_start(rm_btn, False, False, 0)
                    pop_box.pack_start(clr_btn, False, False, 0)
                    pop.add(pop_box)
                    pop.show_all()
                    pop.popup()

                dots_btn.connect("clicked", _on_dots_clicked)
                card_wrap.pack_start(card, True, True, 0)
                card_wrap.pack_start(dots_btn, False, False, 0)
                self.recent_cards_box.pack_start(card_wrap, False, False, 0)
        self.recent_cards_box.show_all()

    def open_page_inspector(self):
        raw_txt = self.pdf_entry.get_text() if hasattr(self, "pdf_entry") else ""
        paths = _parse_input_paths(raw_txt) if "_parse_input_paths" in globals() else ([raw_txt.strip()] if raw_txt.strip() else [])
        if not paths:
            self._show_error("No Input File", "Please choose a valid PDF or image file first.")
            return
        if not hasattr(self, "inspected_texts") or not isinstance(self.inspected_texts, dict):
            self.inspected_texts = {}
        self.inspected_texts.update(_load_pages_from_proj_dir(paths[0]))
        _save_recent_book(
            paths[0],
            lang=self.lang_combo.get_active_text() if hasattr(self, "lang_combo") and self.lang_combo.get_active_text() else "mya2",
            dpi=int(self.dpi_spin.get_value()) if hasattr(self, "dpi_spin") else 250,
            page_range=self.range_entry.get_text().strip() if hasattr(self, "range_entry") and hasattr(self, "range_chk") and self.range_chk.get_active() else "",
        )
        self._rebuild_recent_cards()

        def _on_saved(page_num: int, edited_text: str):
            self.inspected_texts[page_num] = edited_text
            _save_page_to_proj_dir(paths[0], page_num, edited_text)
            self.log(f"Saved Page {page_num} ({len(edited_text)} chars) to {_pdflah_proj_dir(paths[0])}")

        PageInspectorWindow(
            parent=self,
            source_paths=paths,
            page_texts=self.inspected_texts,
            on_text_saved=_on_saved,
            start_page=0,
            lang=self.lang_combo.get_active_text() if hasattr(self, "lang_combo") and self.lang_combo.get_active_text() else "mya2",
            tessdata_dir=self.tessdata_entry.get_text().strip() if hasattr(self, "tessdata_entry") else "",
        )



class PhyoMaukOCRApp(Gtk.Window):
    def __init__(self):
        super().__init__(title="phyomaukocr - local pdf, png to EPUB, PDF, DOC (GTK3)")
        self.set_default_size(820, 560)
        self.set_size_request(480, 340)
        self.set_resizable(True)
        self.set_type_hint(Gdk.WindowTypeHint.NORMAL)
        self.stop_event = threading.Event()
        self.worker_thread = None
        self.inspected_texts: dict[int, str] = {}

        self._apply_app_css()
        self._build_ui()
        _rec = _load_recent_books()
        if _rec and os.path.exists(_rec[0].get("path", "")):
            self.pdf_entry.set_text(_rec[0]["path"])
        self._rebuild_recent_cards()
        self.connect("destroy", Gtk.main_quit)

    def _apply_app_css(self):
        provider = Gtk.CssProvider()
        css = b"""
        window {
            background-color: #1e1e2e;
            color: #f8f8f2;
        }
        frame > label {
            color: #89b4fa;
            font-weight: bold;
        }
        textview.log-view text {
            font-family: "DejaVu Sans Mono", monospace;
            font-size: 9.5pt;
            background-color: #11111b;
            color: #cdd6f4;
        }
        textview.log-view {
            background-color: #11111b;
            color: #cdd6f4;
        }
        """
        provider.load_from_data(css)
        screen = Gdk.Screen.get_default()
        if screen is not None:
            Gtk.StyleContext.add_provider_for_screen(
                screen, provider, Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION
            )

    def _build_ui(self):
        main = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10)
        main.set_border_width(14)
        self.add(main)

        title_lbl = Gtk.Label(label="phyomaukocr - local pdf, png to EPUB, PDF, DOC")
        title_lbl.set_xalign(0.0)
        main.pack_start(title_lbl, False, False, 0)

        sub_lbl = Gtk.Label(label="Offline conversion using Tesseract Myanmar traineddata with Pango/HarfBuzz shaping.")
        sub_lbl.set_xalign(0.0)
        main.pack_start(sub_lbl, False, False, 0)

        # File & OCR setup frame
        file_frame = Gtk.Frame(label="Input File & Tesseract Settings")
        main.pack_start(file_frame, False, False, 0)
        grid = Gtk.Grid(column_spacing=8, row_spacing=6)
        grid.set_border_width(10)
        file_frame.add(grid)

        grid.attach(Gtk.Label(label="PDF / Image:", xalign=0.0), 0, 0, 1, 1)
        self.pdf_entry = Gtk.Entry()
        self.pdf_entry.set_hexpand(True)
        self.pdf_entry.connect("changed", lambda _e: self._record_current_recent())
        grid.attach(self.pdf_entry, 1, 0, 1, 1)

        browse_pdf_btn = Gtk.Button(label="Browse...")
        browse_pdf_btn.connect("clicked", lambda _b: self.browse_pdf())
        grid.attach(browse_pdf_btn, 2, 0, 1, 1)
        recent_btn = Gtk.Button(label="Recent...")
        recent_btn.set_sensitive(True)
        recent_btn.connect("clicked", lambda _b: self._on_recent_books())
        grid.attach(recent_btn, 2, 1, 1, 1)

        inspect_btn = Gtk.Button(label="Page Inspector")
        inspect_btn.connect("clicked", lambda _b: self.open_page_inspector())
        grid.attach(inspect_btn, 3, 0, 1, 1)

        grid.attach(Gtk.Label(label="Tessdata Dir:", xalign=0.0), 0, 1, 1, 1)
        self.tessdata_entry = Gtk.Entry()
        self.tessdata_entry.set_text("/usr/share/tesseract-ocr/5/tessdata")
        self.tessdata_entry.set_hexpand(True)
        grid.attach(self.tessdata_entry, 1, 1, 2, 1)

        browse_td_btn = Gtk.Button(label="Folder...")
        browse_td_btn.connect("clicked", lambda _b: self.browse_tessdata())
        grid.attach(browse_td_btn, 3, 1, 1, 1)

        opts_box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=12)
        grid.attach(opts_box, 0, 2, 4, 1)

        opts_box.pack_start(Gtk.Label(label="Lang:"), False, False, 0)
        self.lang_combo = Gtk.ComboBoxText()
        for code in ("mya2", "mya"):
            self.lang_combo.append_text(code)
        self.lang_combo.append_text("surya-pali")
        self.lang_combo.append_text("eng")
        self.lang_combo.set_active(0)
        opts_box.pack_start(self.lang_combo, False, False, 0)

        opts_box.pack_start(Gtk.Label(label="DPI:"), False, False, 0)
        adj = Gtk.Adjustment(value=250, lower=100, upper=600, step_increment=25, page_increment=50, page_size=0)
        self.dpi_spin = Gtk.SpinButton(adjustment=adj, climb_rate=0, digits=0)
        opts_box.pack_start(self.dpi_spin, False, False, 0)

        # OCR behavior & page range frame
        ocr_frame = Gtk.Frame(label="OCR Behavior & Page Range")
        main.pack_start(ocr_frame, False, False, 0)
        ocr_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=6)
        ocr_box.set_border_width(10)
        ocr_frame.add(ocr_box)

        self.skip_ocr_chk = Gtk.CheckButton(label="Skip OCR when page has text")
        self.skip_ocr_chk.connect("toggled", self._on_skip_toggle)
        ocr_box.pack_start(self.skip_ocr_chk, False, False, 0)

        self.hybrid_chk = Gtk.CheckButton(label="Do OCR on scanned text and also add existing text layer")
        self.hybrid_chk.set_active(True)
        self.hybrid_chk.connect("toggled", self._on_hybrid_toggle)
        ocr_box.pack_start(self.hybrid_chk, False, False, 0)

        range_box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        ocr_box.pack_start(range_box, False, False, 0)

        self.range_chk = Gtk.CheckButton(label="Page Range:")
        self.range_chk.connect("toggled", self._toggle_page_range_entry)
        range_box.pack_start(self.range_chk, False, False, 0)

        self.range_entry = Gtk.Entry()
        self.range_entry.set_text("1-10, 15, 20-25")
        self.range_entry.set_sensitive(False)
        range_box.pack_start(self.range_entry, False, False, 0)

        range_box.pack_start(Gtk.Label(label="(blank = all pages; e.g. 2, 5, 1-50)"), False, False, 0)

        # Output formats frame
        out_frame = Gtk.Frame(label="Output Formats & PDF Text Layer")
        main.pack_start(out_frame, False, False, 0)
        out_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=6)
        out_box.set_border_width(10)
        out_frame.add(out_box)

        fmt_box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=16)
        out_box.pack_start(fmt_box, False, False, 0)

        self.epub_chk = Gtk.CheckButton(label="EPUB 3 (.epub)")
        self.epub_chk.set_active(True)
        fmt_box.pack_start(self.epub_chk, False, False, 0)

        self.pdf_chk = Gtk.CheckButton(label="PDF (.pdf)")
        self.pdf_chk.set_active(True)
        self.pdf_chk.connect("toggled", self._toggle_pdf_modes)
        fmt_box.pack_start(self.pdf_chk, False, False, 0)

        self.doc_chk = Gtk.CheckButton(label="DOC (.docx)")
        fmt_box.pack_start(self.doc_chk, False, False, 0)

        self.rb_overlay = Gtk.RadioButton.new_with_label(
            None, "PDF Option 1: Add OCR text layer on existing imaged text (keep original)"
        )
        out_box.pack_start(self.rb_overlay, False, False, 0)

        self.rb_replace = Gtk.RadioButton.new_with_label_from_widget(
            self.rb_overlay, "PDF Option 2: Replace page with new OCR text layer"
        )
        out_box.pack_start(self.rb_replace, False, False, 0)

        recent_frame = Gtk.Frame()
        recent_hdr = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        recent_hdr.pack_start(Gtk.Label(label="Continue a book (Recent Projects)"), False, False, 0)
        clear_recent_btn = Gtk.Button(label="Clear Recent")
        clear_recent_btn.connect("clicked", lambda _b: self._clear_all_recent())
        recent_hdr.pack_end(clear_recent_btn, False, False, 0)
        recent_hdr.show_all()
        recent_frame.set_label_widget(recent_hdr)
        recent_scroll = Gtk.ScrolledWindow()
        recent_scroll.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.NEVER)
        recent_scroll.set_min_content_height(78)
        self.recent_cards_box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        self.recent_cards_box.set_border_width(8)
        recent_scroll.add(self.recent_cards_box)
        recent_frame.add(recent_scroll)
        main.pack_start(recent_frame, False, False, 0)

        # Action buttons + thumbnail strip
        act_box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=10)
        main.pack_start(act_box, False, False, 0)

        self.start_btn = Gtk.Button(label="Convert to EPUB, PDF, DOC")
        self.start_btn.connect("clicked", lambda _b: self.start_conversion())
        act_box.pack_start(self.start_btn, False, False, 0)

        self.stop_btn = Gtk.Button(label="Stop")
        self.stop_btn.set_sensitive(False)
        self.stop_btn.connect("clicked", lambda _b: self.stop_conversion())
        act_box.pack_start(self.stop_btn, False, False, 0)

        self.status_lbl = Gtk.Label(label="Ready.")
        self.status_lbl.set_xalign(0.0)
        act_box.pack_start(self.status_lbl, True, True, 6)


        # Log view
        log_scroll = Gtk.ScrolledWindow()
        log_scroll.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        log_scroll.set_size_request(120, 90)
        self.log_view = Gtk.TextView()
        self.log_view.set_editable(False)
        self.log_view.set_cursor_visible(False)
        self.log_view.set_wrap_mode(Gtk.WrapMode.WORD_CHAR)
        self.log_view.get_style_context().add_class("log-view")
        log_scroll.add(self.log_view)
        main.pack_start(log_scroll, True, True, 0)
        self.log_view.get_buffer().set_text("$ phyomaukocr ready (GTK3 / Pango / Tesseract)\n")

        # Progress bar & duration
        prog_box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=10)
        main.pack_start(prog_box, False, False, 0)

        self.progress_bar = Gtk.ProgressBar()
        self.progress_bar.set_hexpand(True)
        prog_box.pack_start(self.progress_bar, True, True, 0)

        self.duration_lbl = Gtk.Label(label="0%  |  Duration: 00:00  |  Est. Remaining: --:--")
        prog_box.pack_end(self.duration_lbl, False, False, 0)

    def _on_skip_toggle(self, btn):
        if btn.get_active():
            self.hybrid_chk.set_active(False)

    def _on_hybrid_toggle(self, btn):
        if btn.get_active():
            self.skip_ocr_chk.set_active(False)

    def _toggle_page_range_entry(self, btn):
        self.range_entry.set_sensitive(btn.get_active())

    def _toggle_pdf_modes(self, btn):
        active = btn.get_active()
        self.rb_overlay.set_sensitive(active)
        self.rb_replace.set_sensitive(active)

    def browse_pdf(self):
        dialog = Gtk.FileChooserDialog(
            title="Select PDF or Image",
            parent=self,
            action=Gtk.FileChooserAction.OPEN,
        )
        dialog.add_buttons(
            Gtk.STOCK_CANCEL, Gtk.ResponseType.CANCEL,
            Gtk.STOCK_OPEN, Gtk.ResponseType.OK,
        )
        cur = self.pdf_entry.get_text().strip()
        if cur:
            dialog.set_current_folder(os.path.dirname(cur) if os.path.isfile(cur) else cur)
        if dialog.run() == Gtk.ResponseType.OK:
            self.pdf_entry.set_text(dialog.get_filename() or "")
        dialog.destroy()

    def browse_tessdata(self):
        dialog = Gtk.FileChooserDialog(
            title="Select Tessdata Directory",
            parent=self,
            action=Gtk.FileChooserAction.SELECT_FOLDER,
        )
        dialog.add_buttons(
            Gtk.STOCK_CANCEL, Gtk.ResponseType.CANCEL,
            Gtk.STOCK_OPEN, Gtk.ResponseType.OK,
        )
        cur = self.tessdata_entry.get_text().strip()
        if cur and os.path.isdir(cur):
            dialog.set_current_folder(cur)
        if dialog.run() == Gtk.ResponseType.OK:
            self.tessdata_entry.set_text(dialog.get_filename() or "")
        dialog.destroy()

    def _record_current_recent(self):
        cur = self.pdf_entry.get_text().strip() if hasattr(self, "pdf_entry") else ""
        if cur:
            lang = self.lang_combo.get_active_text() if hasattr(self, "lang_combo") and hasattr(self.lang_combo, "get_active_text") else ""
            dpi = self.dpi_spin.get_value_as_int() if hasattr(self, "dpi_spin") else 250
            rng = self.range_entry.get_text().strip() if hasattr(self, "range_entry") else ""
            _save_recent_book(cur, lang or "", dpi, rng)



    def _on_card_button_press(self, _widget, event, item):
        return False



    def _on_recent_books(self):
        items = _load_recent_books()
        dlg = Gtk.Dialog(title="Recent Projects", transient_for=self, flags=0)
        dlg_clr_btn = dlg.add_button("Clear All", Gtk.ResponseType.NONE)
        dlg_clr_btn.connect("clicked", lambda _b: (self._clear_all_recent(), dlg.response(Gtk.ResponseType.CANCEL)))
        dlg.add_button("Close", Gtk.ResponseType.CLOSE)
        dlg.set_default_size(680, 340)
        box = dlg.get_content_area()
        box.set_border_width(10)
        if not items:
            box.pack_start(Gtk.Label(label="No recent projects saved yet."), True, True, 10)
        else:
            lb = Gtk.ListBox()
            for item in items:
                row = Gtk.ListBoxRow()
                full_path = item.get("path", "")
                title = os.path.basename(full_path) or full_path
                lbl = Gtk.Label(label=f"{title}  [{item.get('lang') or 'mya2'} | {item.get('dpi', 250)} DPI] — {full_path}")
                lbl.set_xalign(0.0)
                lbl.set_margin_top(6)
                lbl.set_margin_bottom(6)
                lbl.set_margin_start(8)
                lbl.set_margin_end(8)
                row.add(lbl)
                row._recent_item = item
                lb.add(row)
            def _pick(_lb, row):
                self._apply_recent_item(getattr(row, "_recent_item", None))
                dlg.response(Gtk.ResponseType.OK)
            lb.connect("row-activated", _pick)
            box.pack_start(lb, True, True, 0)
        dlg.show_all()
        dlg.run()
        dlg.destroy()


    def _show_error(self, title: str, message: str):
        def _dlg():
            md = Gtk.MessageDialog(
                transient_for=self,
                flags=0,
                message_type=Gtk.MessageType.ERROR,
                buttons=Gtk.ButtonsType.OK,
                text=title,
            )
            md.format_secondary_text(message)
            md.run()
            md.destroy()
            return False

        GLib.idle_add(_dlg)

    def log(self, message: str):
        def _append():
            buf = self.log_view.get_buffer()
            end_iter = buf.get_end_iter()
            buf.insert(end_iter, message + "\n")
            mark = buf.create_mark(None, buf.get_end_iter(), False)
            self.log_view.scroll_to_mark(mark, 0.0, True, 0.0, 1.0)
            return False

        GLib.idle_add(_append)

    def update_progress(self, completed: int, total: int, start_time: float):
        pct = (completed / total) * 100.0 if total > 0 else 0.0
        elapsed = time.time() - start_time
        rem = (elapsed / completed) * (total - completed) if completed > 0 and total > completed else 0.0

        def _update():
            self.progress_bar.set_fraction(min(max(pct / 100.0, 0.0), 1.0))
            self.duration_lbl.set_text(
                f"{pct:.0f}%  |  Duration: {format_seconds(elapsed)}  |  Est. Remaining: {format_seconds(rem)}"
            )
            return False

        GLib.idle_add(_update)

    def start_conversion(self):
        paths = _parse_input_paths(self.pdf_entry.get_text())
        if not paths:
            self._show_error("Missing Input", "Please select a valid PDF or image file.")
            return
        if not (self.epub_chk.get_active() or self.pdf_chk.get_active() or self.doc_chk.get_active()):
            self._show_error("No Output Selected", "Select at least one output format (EPUB, PDF, or DOC).")
            return

        self.stop_event.clear()
        self.start_btn.set_sensitive(False)
        self.stop_btn.set_sensitive(True)
        self.worker_thread = threading.Thread(target=self._run_job, args=(paths[0],), daemon=True)
        self.worker_thread.start()

    def stop_conversion(self):
        self.stop_event.set()
        self.log("Stopping conversion...")

    def _run_job(self, pdf_path: str):
        start_time = time.time()
        tessdata_dir = self.tessdata_entry.get_text().strip()
        lang = self.lang_combo.get_active_text() or "mya2"
        dpi = int(self.dpi_spin.get_value())
        skip_ocr = self.skip_ocr_chk.get_active()
        hybrid_text = self.hybrid_chk.get_active()
        pdf_mode = "replace" if self.rb_replace.get_active() else "overlay"
        base_out = os.path.splitext(pdf_path)[0] + f"_{lang}_ocr"

        try:
            if tessdata_dir and os.path.isdir(tessdata_dir):
                os.environ["TESSDATA_PREFIX"] = tessdata_dir
            tess_cfg = f'--tessdata-dir "{tessdata_dir}"' if tessdata_dir else ""

            doc = fitz.open(pdf_path)
            total_doc_pages = len(doc)
            if self.range_chk.get_active():
                target_indices = parse_page_selection(self.range_entry.get_text(), total_doc_pages)
            else:
                target_indices = list(range(total_doc_pages))

            total_selected = len(target_indices)
            self.log(f"$ fitz.open('{pdf_path}')  # {total_doc_pages} pages (selected: {total_selected})")

            out_pdf_doc = fitz.open() if self.pdf_chk.get_active() else None
            word_doc = Document() if self.doc_chk.get_active() else None
            epub_book = epub.EpubBook() if self.epub_chk.get_active() else None
            epub_chapters = []

            if epub_book:
                epub_book.set_identifier(f"phyomaukocr-{int(start_time)}")
                epub_book.set_title(os.path.basename(base_out))
                epub_book.set_language("my")

            for idx_pos, page_idx in enumerate(target_indices, start=1):
                if self.stop_event.is_set():
                    self.log("Job stopped by user.")
                    break

                page_num_display = page_idx + 1
                GLib.idle_add(
                    lambda p=page_num_display: self.status_lbl.set_text(
                        f"Page {p}/{total_doc_pages}: OCR ({lang}) at {dpi} DPI..."
                    )
                    or False
                )

                page = doc[page_idx]
                existing_text = unicodedata.normalize("NFC", page.get_text("text") or "").strip()

                if page_num_display in self.inspected_texts:
                    final_page_text = self.inspected_texts[page_num_display]
                    if out_pdf_doc is not None:
                        out_pdf_doc.insert_pdf(doc, from_page=page_idx, to_page=page_idx)
                    self.log(f"Page {page_num_display}/{total_doc_pages}: using saved Inspector text")
                elif skip_ocr and existing_text:
                    final_page_text = existing_text
                    if out_pdf_doc is not None:
                        out_pdf_doc.insert_pdf(doc, from_page=page_idx, to_page=page_idx)
                    self.log(f"Page {page_num_display}/{total_doc_pages}: skipped OCR (existing text kept)")
                else:
                    pix = page.get_pixmap(dpi=dpi)
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    self.log(f"$ tesseract <page_{page_num_display}> stdout -l {lang} --dpi {dpi} {tess_cfg}".strip())
                    ocr_text = _run_surya_pali_ocr(img) if _is_pali_lang(lang) else unicodedata.normalize("NFC", pytesseract.image_to_string(img, lang=lang, config=tess_cfg) or "").strip()

                    if hybrid_text and existing_text:
                        final_page_text = f"{existing_text}\n\n{ocr_text}".strip()
                    else:
                        final_page_text = ocr_text or existing_text

                    if out_pdf_doc is not None:
                        if pdf_mode == "overlay":
                            ocr_pdf_bytes = pytesseract.image_to_pdf_or_hocr(
                                img, extension="pdf", lang=lang, config=tess_cfg
                            )
                            with fitz.open("pdf", ocr_pdf_bytes) as ocr_page_doc:
                                out_pdf_doc.insert_pdf(ocr_page_doc)
                        else:
                            new_page = out_pdf_doc.new_page(width=page.rect.width, height=page.rect.height)
                            new_page.insert_textbox(
                                fitz.Rect(36, 36, page.rect.width - 36, page.rect.height - 36),
                                final_page_text,
                                fontsize=11,
                            )

                    self.log(f"Page {page_num_display}/{total_doc_pages}: finished")

                if word_doc is not None:
                    word_doc.add_heading(f"Page {page_num_display}", level=2)
                    word_doc.add_paragraph(final_page_text)
                    if idx_pos < total_selected:
                        word_doc.add_page_break()

                if epub_book is not None:
                    chap = epub.EpubHtml(
                        title=f"Page {page_num_display}",
                        file_name=f"page_{page_num_display:04d}.xhtml",
                        lang="my",
                    )
                    escaped_html = html.escape(final_page_text).replace("\n", "<br/>")
                    chap.content = f"<h2>Page {page_num_display}</h2><p>{escaped_html}</p>"
                    epub_book.add_item(chap)
                    epub_chapters.append(chap)

                self.update_progress(idx_pos, total_selected, start_time)

            doc.close()

            saved_files = []
            if out_pdf_doc is not None and len(out_pdf_doc) > 0:
                pdf_out_path = f"{base_out}.pdf"
                self.log(f"$ write_pdf('{pdf_out_path}', garbage=4, deflate=True)")
                out_pdf_doc.save(pdf_out_path, garbage=4, deflate=True)
                out_pdf_doc.close()
                saved_files.append(pdf_out_path)

            if word_doc is not None:
                docx_out_path = f"{base_out}.docx"
                self.log(f"$ write_docx('{docx_out_path}')")
                word_doc.save(docx_out_path)
                saved_files.append(docx_out_path)

            if epub_book is not None and epub_chapters:
                epub_book.toc = tuple(epub_chapters)
                epub_book.add_item(epub.EpubNcx())
                epub_book.add_item(epub.EpubNav())
                epub_book.spine = ["nav"] + epub_chapters
                epub_out_path = f"{base_out}.epub"
                self.log(f"$ write_epub('{epub_out_path}')")
                epub.write_epub(epub_out_path, epub_book)
                saved_files.append(epub_out_path)

            total_elapsed = format_seconds(time.time() - start_time)
            self.log(f"\nCompleted in {total_elapsed}. Saved files:")
            for f in saved_files:
                self.log(f" -> {f}")

            GLib.idle_add(lambda: self.status_lbl.set_text(f"Done! Total Duration: {total_elapsed}") or False)
            GLib.idle_add(
                lambda: self.duration_lbl.set_text(f"100%  |  Total Duration: {total_elapsed}") or False
            )

        except Exception as exc:
            self.log(f"ERROR: {exc}")
            self._show_error("Conversion Error", str(exc))
            GLib.idle_add(lambda: self.status_lbl.set_text("Error occurred.") or False)
        finally:
            GLib.idle_add(lambda: self.start_btn.set_sensitive(True) or False)
            GLib.idle_add(lambda: self.stop_btn.set_sensitive(False) or False)

    def _remove_recent_item(self, path_str):
        _remove_recent_book(path_str)
        if hasattr(self, "log"):
            self.log(f"$ remove recent '{path_str}'")
        self._rebuild_recent_cards()

    def _clear_all_recent(self):
        _clear_recent_books()
        if hasattr(self, "log"):
            self.log("$ clear all recent projects")
        self._rebuild_recent_cards()

    def _apply_recent_item(self, it):
        if not it:
            return
        path_val = (it.get("path") or "").strip()
        if path_val and hasattr(self, "pdf_entry"):
            self.pdf_entry.set_text(path_val)
            if not hasattr(self, "inspected_texts") or not isinstance(self.inspected_texts, dict):
                self.inspected_texts = {}
            self.inspected_texts.update(_load_pages_from_proj_dir(path_val))
        if it.get("lang") and hasattr(self, "lang_combo") and hasattr(self.lang_combo, "get_model"):
            model = self.lang_combo.get_model()
            if model is not None:
                for idx, row in enumerate(model):
                    if row[0] == it["lang"]:
                        self.lang_combo.set_active(idx)
                        break
        if it.get("dpi") and hasattr(self, "dpi_spin"):
            try:
                self.dpi_spin.set_value(int(it["dpi"]))
            except Exception:
                pass
        if it.get("page_range") is not None and hasattr(self, "range_entry"):
            self.range_entry.set_text(it.get("page_range", "") or "")
        if hasattr(self, "log"):
            self.log(f"$ open recent '{path_val}'")

    def _rebuild_recent_cards(self):
        if not hasattr(self, "recent_cards_box") or self.recent_cards_box is None:
            return
        for child in list(self.recent_cards_box.get_children()):
            self.recent_cards_box.remove(child)
        items = _load_recent_books()[:8]
        if not items:
            empty_lbl = Gtk.Label(label="No recent projects yet.", xalign=0.0)
            self.recent_cards_box.pack_start(empty_lbl, False, False, 4)
        else:
            for it in items:
                full_path = (it.get("path") or "").strip()
                title = os.path.basename(full_path) or full_path
                meta = f"{it.get('lang') or 'mya2'} · {it.get('dpi', 250)} DPI"
                if it.get("page_range"):
                    meta += f" · pages {it['page_range']}"

                card_wrap = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=2)
                card = Gtk.Button()
                card.set_tooltip_text(full_path)
                card_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=2)
                card_box.set_border_width(6)
                t_lbl = Gtk.Label(label=title, xalign=0.0)
                t_lbl.set_ellipsize(3)
                t_lbl.set_max_width_chars(24)
                m_lbl = Gtk.Label(label=meta, xalign=0.0)
                p_lbl = Gtk.Label(label=full_path, xalign=0.0)
                p_lbl.set_ellipsize(1)
                p_lbl.set_max_width_chars(24)
                card_box.pack_start(t_lbl, False, False, 0)
                card_box.pack_start(m_lbl, False, False, 0)
                card_box.pack_start(p_lbl, False, False, 0)
                card.add(card_box)
                card.connect("clicked", lambda _b, item=it: self._apply_recent_item(item))

                dots_btn = Gtk.Button(label="...")
                dots_btn.set_tooltip_text("Recent project options")
                dots_btn.set_relief(Gtk.ReliefStyle.NONE)

                def _on_dots_clicked(btn, target_path=full_path):
                    pop = Gtk.Popover.new(btn)
                    btn._pop = pop
                    pop_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
                    pop_box.set_border_width(6)

                    rm_btn = Gtk.Button(label="Remove this recent")
                    rm_btn.connect("clicked", lambda _b, pth=target_path, pv=pop: (pv.popdown(), self._remove_recent_item(pth)))

                    clr_btn = Gtk.Button(label="Clear all recents")
                    clr_btn.connect("clicked", lambda _b, pv=pop: (pv.popdown(), self._clear_all_recent()))

                    pop_box.pack_start(rm_btn, False, False, 0)
                    pop_box.pack_start(clr_btn, False, False, 0)
                    pop.add(pop_box)
                    pop.show_all()
                    pop.popup()

                dots_btn.connect("clicked", _on_dots_clicked)
                card_wrap.pack_start(card, True, True, 0)
                card_wrap.pack_start(dots_btn, False, False, 0)
                self.recent_cards_box.pack_start(card_wrap, False, False, 0)
        self.recent_cards_box.show_all()

    def open_page_inspector(self):
        raw_txt = self.pdf_entry.get_text() if hasattr(self, "pdf_entry") else ""
        paths = _parse_input_paths(raw_txt) if "_parse_input_paths" in globals() else ([raw_txt.strip()] if raw_txt.strip() else [])
        if not paths:
            self._show_error("No Input File", "Please choose a valid PDF or image file first.")
            return
        if not hasattr(self, "inspected_texts") or not isinstance(self.inspected_texts, dict):
            self.inspected_texts = {}
        self.inspected_texts.update(_load_pages_from_proj_dir(paths[0]))
        _save_recent_book(
            paths[0],
            lang=self.lang_combo.get_active_text() if hasattr(self, "lang_combo") and self.lang_combo.get_active_text() else "mya2",
            dpi=int(self.dpi_spin.get_value()) if hasattr(self, "dpi_spin") else 250,
            page_range=self.range_entry.get_text().strip() if hasattr(self, "range_entry") and hasattr(self, "range_chk") and self.range_chk.get_active() else "",
        )
        self._rebuild_recent_cards()

        def _on_saved(page_num: int, edited_text: str):
            self.inspected_texts[page_num] = edited_text
            _save_page_to_proj_dir(paths[0], page_num, edited_text)
            self.log(f"Saved Page {page_num} ({len(edited_text)} chars) to {_pdflah_proj_dir(paths[0])}")

        PageInspectorWindow(
            parent=self,
            source_paths=paths,
            page_texts=self.inspected_texts,
            on_text_saved=_on_saved,
            start_page=0,
            lang=self.lang_combo.get_active_text() if hasattr(self, "lang_combo") and self.lang_combo.get_active_text() else "mya2",
            tessdata_dir=self.tessdata_entry.get_text().strip() if hasattr(self, "tessdata_entry") else "",
        )



def main():
    GLib.set_prgname("phyomaukocr")
    Gtk.Window.set_default_icon_name("accessories-text-editor")
    app = PhyoMaukOCRApp()
    app.show_all()
    Gtk.main()


if __name__ == "__main__":
    main()
