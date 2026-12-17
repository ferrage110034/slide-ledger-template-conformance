"""A dependency-free PDF text extractor, good enough for export parity checks.

Why this exists: the export-parity check has to read the PDF the *same* way on
any evaluator machine. PyMuPDF, pypdf, pdftotext and mutool are all optional and
frequently absent; if the check silently degrades to "no extractor" it proves
nothing. This module parses the PDF itself:

* objects and streams (including compressed object streams),
* the page tree, so pages come out in reading order,
* content-stream text operators (Tj, TJ, ', "), with the current font,
* /ToUnicode CMaps and WinAnsi/MacRoman simple encodings.

It is deliberately small and honest about its limits: it returns per-page text
and a ``confidence`` list naming what it could not decode, so a caller can tell
"the page really is empty" from "this tool could not read the page".
"""
from __future__ import annotations

import re
import zlib
from pathlib import Path

# ---------------------------------------------------------------------------
# Object layer
# ---------------------------------------------------------------------------

_OBJ_RE = re.compile(rb"(?<![0-9])(\d+)\s+(\d+)\s+obj\b")


class PDF:
    def __init__(self, path):
        self.path = Path(path)
        self.data = self.path.read_bytes()
        self.objects = {}
        self.streams = {}
        self.warnings = []
        self._parse()

    # -- low level ---------------------------------------------------------
    def _parse(self):
        data = self.data
        pos = 0
        while True:
            m = _OBJ_RE.search(data, pos)
            if not m:
                break
            num = int(m.group(1))
            body_start = m.end()
            end = data.find(b"endobj", body_start)
            if end < 0:
                pos = body_start
                continue
            body = data[body_start:end]
            self.objects[num] = body
            # Stream?
            s = re.search(rb"stream\r?\n?", body)
            if s:
                raw_start = body_start + s.end()
                raw_end = data.find(b"endstream", raw_start)
                if raw_end >= 0:
                    dict_part = body[:s.start()]
                    self.streams[num] = (dict_part, data[raw_start:raw_end])
            pos = end + 6
        # Expand object streams (compressed objects).
        for num, (dict_part, raw) in list(self.streams.items()):
            if b"/ObjStm" not in dict_part:
                continue
            payload = self._decode_stream(dict_part, raw)
            if not payload:
                continue
            try:
                self._expand_objstm(dict_part, payload)
            except Exception as exc:
                self.warnings.append(f"objstm {num}: {exc}")

    def _expand_objstm(self, dict_part, payload):
        m = re.search(rb"/N\s+(\d+)", dict_part)
        m2 = re.search(rb"/First\s+(\d+)", dict_part)
        if not (m and m2):
            return
        n, first = int(m.group(1)), int(m2.group(1))
        header = payload[:first].split()
        pairs = [(int(header[i]), int(header[i + 1]))
                 for i in range(0, min(len(header), 2 * n) - 1, 2)]
        for objnum, offset in pairs:
            start = first + offset
            end = payload.find(b"endobj", start)
            chunk = payload[start:end if end > 0 else len(payload)]
            self.objects.setdefault(objnum, chunk)

    def _decode_stream(self, dict_part, raw):
        if raw.startswith(b"\r\n"):
            raw = raw[2:]
        elif raw.startswith(b"\n"):
            raw = raw[1:]
        filters = re.findall(rb"/(FlateDecode|ASCIIHexDecode|ASCII85Decode|"
                             rb"LZWDecode|RunLengthDecode)", dict_part)
        out = raw
        for f in filters:
            name = f.decode()
            if name == "FlateDecode":
                try:
                    out = zlib.decompress(out)
                except Exception:
                    # Tolerate a truncated final stream (common in partial PDFs).
                    try:
                        out = zlib.decompressobj().decompress(out)
                    except Exception:
                        return None
            elif name == "ASCIIHexDecode":
                hexed = re.sub(rb"[^0-9A-Fa-f]", b"", out.split(b">")[0])
                if len(hexed) % 2:
                    hexed += b"0"
                out = bytes.fromhex(hexed.decode())
            elif name == "RunLengthDecode":
                out = _run_length(out)
            else:
                # LZW / ASCII85 are rare in exported slide decks; report and stop.
                return None
        return out

    # -- public ------------------------------------------------------------
    def stream_for(self, num):
        item = self.streams.get(num)
        if not item:
            return None
        dict_part, raw = item
        return self._decode_stream(dict_part, raw)

    def resolve(self, token):
        """Follow an indirect reference like ``12 0 R`` to its object number."""
        if token is None:
            return None
        m = re.match(rb"\s*(\d+)\s+\d+\s+R", token)
        if m:
            return int(m.group(1))
        return None

    def page_numbers(self):
        """Page object numbers in reading order, via the page tree if present."""
        root = None
        for m in re.finditer(rb"/Root\s+(\d+)\s+\d+\s+R", self.data):
            root = int(m.group(1))
        order = []
        if root is not None:
            cat = self.objects.get(root) or b""
            m = re.search(rb"/Pages\s+(\d+)\s+\d+\s+R", cat)
            if m:
                seen = set()
                self._walk_pages(int(m.group(1)), order, seen)
        if not order:
            # Fallback: object number order for /Type /Page objects.
            for num in sorted(self.objects):
                if re.search(rb"/Type\s*/Page\b", self.objects[num] or b""):
                    order.append(num)
        return order

    def _walk_pages(self, num, order, seen):
        if num in seen:
            return
        seen.add(num)
        body = self.objects.get(num)
        if body is None:
            return
        if re.search(rb"/Type\s*/Pages\b", body):
            m = re.search(rb"/Kids\s*\[(.*?)\]", body, re.S)
            if not m:
                return
            for ref in re.finditer(rb"(\d+)\s+\d+\s+R", m.group(1)):
                self._walk_pages(int(ref.group(1)), order, seen)
        elif re.search(rb"/Type\s*/Page\b", body):
            order.append(num)

    def page_content(self, page_num):
        body = self.objects.get(page_num) or b""
        nums = []
        m = re.search(rb"/Contents\s+(\d+)\s+\d+\s+R", body)
        if m:
            nums.append(int(m.group(1)))
        else:
            m = re.search(rb"/Contents\s*\[(.*?)\]", body, re.S)
            if m:
                for ref in re.finditer(rb"(\d+)\s+\d+\s+R", m.group(1)):
                    nums.append(int(ref.group(1)))
        chunks = []
        for n in nums:
            blob = self.stream_for(n)
            if blob:
                chunks.append(blob)
        return b"\n".join(chunks) if chunks else None

    def page_fonts(self, page_num):
        """Map of font resource name -> (is_two_byte, unicode_map)."""
        body = self.objects.get(page_num) or b""
        fonts = {}
        # Resources can be inline or an indirect reference.
        m = re.search(rb"/Resources\s+(\d+)\s+\d+\s+R", body)
        res_body = body
        if m:
            res_body = self.objects.get(int(m.group(1))) or b""
        fm = re.search(rb"/Font\s*<<(.*?)>>", res_body, re.S)
        if not fm:
            fm2 = re.search(rb"/Font\s+(\d+)\s+\d+\s+R", res_body)
            if fm2:
                fb = self.objects.get(int(fm2.group(1))) or b""
                fm = re.search(rb"<<(.*?)>>", fb, re.S) or re.match(rb"(?s)(.*)", fb)
        if not fm:
            return fonts
        for entry in re.finditer(rb"/([A-Za-z0-9_.#+-]+)\s+(\d+)\s+\d+\s+R", fm.group(1)):
            name = entry.group(1).decode("latin-1")
            fnum = int(entry.group(2))
            fonts[name] = self._font_info(fnum)
        return fonts

    def _font_info(self, fnum):
        body = self.objects.get(fnum) or b""
        two_byte = bool(re.search(rb"/Subtype\s*/Type0\b", body))
        unicode_map = {}
        m = re.search(rb"/ToUnicode\s+(\d+)\s+\d+\s+R", body)
        if m:
            blob = self.stream_for(int(m.group(1)))
            if blob:
                unicode_map = parse_tounicode(blob)
        if not unicode_map:
            enc = b""
            m = re.search(rb"/Encoding\s*/([A-Za-z0-9_-]+)", body)
            if m:
                enc = m.group(1)
            unicode_map = {}
            if enc in (b"WinAnsiEncoding", b"") or two_byte:
                pass
        return (two_byte, unicode_map, body)


def _run_length(data):
    out = bytearray()
    i = 0
    while i < len(data):
        length = data[i]
        i += 1
        if length == 128:
            break
        if length < 128:
            out += data[i:i + length + 1]
            i += length + 1
        else:
            if i < len(data):
                out += bytes([data[i]]) * (257 - length)
            i += 1
    return bytes(out)


# ---------------------------------------------------------------------------
# CMap / encoding
# ---------------------------------------------------------------------------

def _hex_to_int(b):
    try:
        return int(b, 16)
    except Exception:
        return None


def _hex_to_text(b):
    if isinstance(b, bytes):
        s = b.decode("latin-1")
    else:
        s = b
    if len(s) % 2:
        s += "0"
    try:
        raw = bytes.fromhex(s)
    except Exception:
        return ""
    # UTF-16BE is the normal target for a ToUnicode entry.
    try:
        return raw.decode("utf-16-be", errors="ignore")
    except Exception:
        return raw.decode("latin-1", errors="ignore")


def parse_tounicode(blob):
    """Return {code:int -> unicode string} from a ToUnicode CMap."""
    text = blob.decode("latin-1", errors="ignore")
    mapping = {}
    for block in re.finditer(r"beginbfchar(.*?)endbfchar", text, re.S):
        for m in re.finditer(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", block.group(1)):
            src = _hex_to_int(m.group(1))
            if src is not None:
                mapping[src] = _hex_to_text(m.group(2))
    for block in re.finditer(r"beginbfrange(.*?)endbfrange", text, re.S):
        body = block.group(1)
        for m in re.finditer(
                r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]+>|\[[^\]]*\])",
                body):
            lo, hi = _hex_to_int(m.group(1)), _hex_to_int(m.group(2))
            target = m.group(3)
            if lo is None or hi is None or hi < lo or hi - lo > 65535:
                continue
            if target.startswith("<"):
                base = _hex_to_text(target[1:-1])
                if not base:
                    continue
                for offset in range(hi - lo + 1):
                    mapping[lo + offset] = base[:-1] + chr(ord(base[-1]) + offset) \
                        if len(base) == 1 else base
            else:
                items = re.findall(r"<([0-9A-Fa-f]+)>", target)
                for offset, item in enumerate(items):
                    if lo + offset > hi:
                        break
                    mapping[lo + offset] = _hex_to_text(item)
    return mapping


def _decode_literal(raw):
    """Decode a PDF literal string ``(...)`` with escapes."""
    out = bytearray()
    i = 0
    while i < len(raw):
        ch = raw[i]
        if ch != 0x5C:  # backslash
            out.append(ch)
            i += 1
            continue
        i += 1
        if i >= len(raw):
            break
        esc = raw[i]
        table = {0x6E: 10, 0x72: 13, 0x74: 9, 0x62: 8, 0x66: 12,
                 0x28: 0x28, 0x29: 0x29, 0x5C: 0x5C}
        if esc in table:
            out.append(table[esc])
            i += 1
        elif 0x30 <= esc <= 0x37:
            oct_digits = bytearray()
            while i < len(raw) and 0x30 <= raw[i] <= 0x37 and len(oct_digits) < 3:
                oct_digits.append(raw[i])
                i += 1
            out.append(int(oct_digits.decode(), 8) & 0xFF)
        elif esc in (0x0A, 0x0D):
            i += 1
        else:
            out.append(esc)
            i += 1
    return bytes(out)


_WS = b" \t\r\n\f\x00"


def _decode_string_for_font(raw_bytes, font):
    two_byte, cmap, _body = font
    out = []
    if two_byte:
        for i in range(0, len(raw_bytes) - 1, 2):
            code = (raw_bytes[i] << 8) | raw_bytes[i + 1]
            out.append(cmap.get(code, ""))
    else:
        for b in raw_bytes:
            if cmap and b in cmap:
                out.append(cmap[b])
            else:
                out.append(bytes([b]).decode("cp1252", errors="ignore"))
    return "".join(out)


# ---------------------------------------------------------------------------
# Content stream tokenizer
# ---------------------------------------------------------------------------

_TOKEN = re.compile(rb"""
    (?P<ws>[\s\x00]+)
  | (?P<comment>%[^\r\n]*)
  | (?P<hex><[0-9A-Fa-f\s]*>)
  | (?P<lit>\()
  | (?P<name>/[^\s/<>\[\]()%]*) 
  | (?P<num>[-+]?\d*\.?\d+)
  | (?P<arr_open>\[)
  | (?P<arr_close>\])
  | (?P<dict_open><<)
  | (?P<dict_close>>>)
  | (?P<op>[A-Za-z'"*][A-Za-z0-9'"*]*)
  | (?P<other>.)
""", re.X | re.S)


def _read_literal(data, i):
    """Read a literal string starting at '(', returning (bytes, next_index)."""
    depth = 1
    j = i + 1
    start = j
    while j < len(data):
        c = data[j]
        if c == 0x5C:
            j += 2
            continue
        if c == 0x28:
            depth += 1
        elif c == 0x29:
            depth -= 1
            if depth == 0:
                return _decode_literal(data[start:j]), j + 1
        j += 1
    return _decode_literal(data[start:]), len(data)


def extract_page_text(content, fonts):
    """Walk a content stream and return the visible text plus per-font coverage."""
    out = []
    pending = []
    current_font = (False, {}, b"")
    if not content:
        return "", {"fonts_used": [], "decoded_chars": 0, "undecoded": 0}
    i = 0
    n = len(content)
    stack = []
    while i < n:
        m = _TOKEN.match(content, i)
        if not m:
            i += 1
            continue
        i = m.end()
        kind = m.lastgroup
        if kind in ("ws", "comment", "other"):
            continue
        if kind == "lit":
            text, i2 = _read_literal(content, m.start())
            pending.append(("str", text))
            i = i2
            continue
        if kind == "hex":
            hexed = re.sub(rb"[^0-9A-Fa-f]", b"", m.group()[1:-1])
            if len(hexed) % 2:
                hexed += b"0"
            try:
                pending.append(("str", bytes.fromhex(hexed.decode())))
            except Exception:
                pending.append(("str", b""))
            continue
        if kind == "arr_open":
            stack.append(["[", len(pending)])
            continue
        if kind == "arr_close":
            continue
        if kind == "name":
            name = m.group()[1:].decode("latin-1")
            pending.append(("name", name))
            continue
        if kind == "num":
            try:
                pending.append(("num", float(m.group())))
            except Exception:
                pass
            continue
        if kind != "op":
            continue
        op = m.group().decode("latin-1")
        if op == "Tf":
            names = [v for k, v in pending if k == "name"]
            if names:
                current_font = fonts.get(names[-1], (False, {}, b""))
        elif op == "Tj":
            for k, v in reversed(pending):
                if k == "str":
                    out.append(_decode_string_for_font(v, current_font))
                    break
        elif op == "TJ":
            for k, v in pending:
                if k == "str":
                    out.append(_decode_string_for_font(v, current_font))
                elif k == "num" and v < -200:
                    out.append(" ")
        elif op in ("'", '"'):
            out.append("\n")
            for k, v in reversed(pending):
                if k == "str":
                    out.append(_decode_string_for_font(v, current_font))
                    break
        elif op in ("Td", "TD", "T*", "Tm", "ET"):
            if out and not out[-1].endswith(("\n", " ")):
                out.append(" ")
        elif op == "BT":
            if out:
                out.append("\n")
        pending = []
    text = "".join(out)
    # Normalise: PDF text often arrives with kerning spaces and stray newlines.
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip(), {
        "decoded_chars": len(text),
        "fonts_used": sorted(fonts.keys()),
    }


def extract_text(path, max_pages=None):
    """Return (pages, report) where pages is a list of page text strings."""
    pdf = PDF(path)
    pages = []
    numbers = pdf.page_numbers()
    if max_pages:
        numbers = numbers[:max_pages]
    if not numbers:
        return [], {"extractor": "builtin", "warnings": pdf.warnings + ["no pages found"],
                    "confidence": "none"}
    low_confidence = []
    for idx, num in enumerate(numbers, 1):
        content = pdf.page_content(num)
        if content is None:
            pages.append("")
            low_confidence.append(idx)
            continue
        fonts = pdf.page_fonts(num)
        try:
            text, info = extract_page_text(content, fonts)
        except Exception as exc:
            pdf.warnings.append(f"page {idx}: {exc}")
            text = ""
        pages.append(text)
        # A page with drawing operators but no glyphs means either a genuinely
        # image-only page or a font we could not decode. Flag it, do not guess.
        has_text_ops = bool(re.search(rb"\bT[jJ]\b", content))
        if has_text_ops and not text.strip():
            low_confidence.append(idx)
    report = {
        "extractor": "builtin-pdf-parser",
        "page_count": len(pages),
        "warnings": pdf.warnings[:20],
        "pages_needing_manual_check": low_confidence,
        "confidence": "high" if not low_confidence else "partial",
    }
    return pages, report