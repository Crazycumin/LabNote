# -*- coding: utf-8 -*-
"""docparse.py —— 把 Word / PDF / 纯文本 / 图片变成一份可解析的纯文本。

设计约束（和 app.py 一致）：
  * 默认只用 Python 标准库；OCR 是**可选增强**，装了才启用，没装功能不崩；
  * 只做「文件字节 → 文本」这一件事。步骤、参数的抽取仍然交给 app.py 里
    已有的 parse_note / AI，不在这里重复实现；
  * 失败要给出人话原因（DocError），调用方把它显示给用户。

支持：
  .docx   Word 2007+（zip + XML，段落、标题、表格）
  .doc    老格式，读不了，明确告知另存
  .pdf    文字层 PDF（FlateDecode、Type0/Identity-H + ToUnicode、简单字体）
  .txt/.md 纯文本（utf-8 / gb18030 自动判断）
  .jpg/.png/... 图片 → OCR（需要 pip install rapidocr onnxruntime）

不支持（会返回 warn，不会崩）：
  * 扫描件 PDF（没有文字层）——那需要 OCR；
  * 加密 PDF。
"""

import importlib
import io
import re
import struct
import sys
import threading
import time
import zipfile
import zlib
import xml.etree.ElementTree as ET

MAX_CHARS = 200_000          # 一篇文章的上限，够一份操作规程用
MAX_PAGES = 60
MAX_UNZIPPED_BYTES = 32 * 1024 * 1024   # 解压后上限：挡住 zip/Flate 炸弹
MAX_PDF_OBJECTS = 20_000               # 不无限扫对象表
MAX_CMAP_BYTES = 2 * 1024 * 1024       # ToUnicode CMap 上限
MAX_IMAGE_PIXELS = 40_000_000          # OCR 前先按图片头校验像素数


def _zip_read(z, name):
    """按块读取 zip 条目并限制解压后总量；不直接 z.read() 一次性解压。"""
    try:
        info = z.getinfo(name)
    except KeyError:
        raise DocError("这个压缩包里没有 Word 正文，可能不是 Word 文档。")
    if info.file_size > MAX_UNZIPPED_BYTES:
        raise DocError("文档解压后太大，已拒绝处理。")
    chunks, total = [], 0
    try:
        with z.open(info) as f:
            while True:
                chunk = f.read(64 * 1024)
                if not chunk:
                    break
                total += len(chunk)
                if total > MAX_UNZIPPED_BYTES:
                    raise DocError("文档解压后太大，已拒绝处理。")
                chunks.append(chunk)
    except DocError:
        raise
    except Exception:
        raise DocError("这个压缩包解压失败，可能已损坏。")
    return b"".join(chunks)


def _pdf_decompress(raw):
    """带解压上限的 FlateDecode；超出上限返回空而不是继续分配。"""
    for wbits in (15, -15):
        try:
            d = zlib.decompressobj(wbits)
            out = d.decompress(raw, MAX_UNZIPPED_BYTES + 1)
            if len(out) > MAX_UNZIPPED_BYTES or d.unconsumed_tail:
                return b""
            out += d.flush()
            if len(out) > MAX_UNZIPPED_BYTES:
                return b""
            return out
        except zlib.error:
            continue
    return b""


def _image_pixels(data, kind):
    """从图片头读宽高；读不出就返回 None，由调用方拒绝处理。"""
    try:
        if kind == "png" and len(data) >= 24:
            return struct.unpack(">II", data[16:24])
        if kind == "gif" and len(data) >= 10:
            return struct.unpack("<HH", data[6:10])
        if kind == "bmp" and len(data) >= 26:
            return (abs(struct.unpack("<i", data[18:22])[0]),
                    abs(struct.unpack("<i", data[22:26])[0]))
        if kind == "webp" and len(data) >= 30:
            if data[12:16] == b"VP8X":
                w = 1 + int.from_bytes(data[24:27], "little")
                h = 1 + int.from_bytes(data[27:30], "little")
                return w, h
            if data[12:16] == b"VP8 " and len(data) >= 30:
                w = int.from_bytes(data[26:28], "little") & 0x3fff
                h = int.from_bytes(data[28:30], "little") & 0x3fff
                return w, h
            if data[12:16] == b"VP8L" and len(data) >= 25:
                b = int.from_bytes(data[21:25], "little")
                return (b & 0x3fff) + 1, ((b >> 14) & 0x3fff) + 1
        if kind == "jpeg":
            i = 2
            while i + 9 < len(data):
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                i += 2
                if marker in (0xD8, 0xD9):
                    continue
                seglen = struct.unpack(">H", data[i:i + 2])[0]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                              0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h, w = struct.unpack(">HH", data[i + 3:i + 7])
                    return w, h
                i += max(seglen, 2)
        if kind == "tiff" and len(data) >= 8:
            endian = "<" if data[:2] == b"II" else ">"
            off = struct.unpack(endian + "I", data[4:8])[0]
            if off + 2 > len(data):
                return None
            n = struct.unpack(endian + "H", data[off:off + 2])[0]
            w = h = None
            for k in range(n):
                p = off + 2 + k * 12
                if p + 12 > len(data):
                    break
                tag, typ, cnt = struct.unpack(endian + "HHI", data[p:p + 8])
                field = data[p + 8:p + 12]
                val = struct.unpack(endian + "H", field[:2])[0] if typ == 3 else None
                if tag == 256 and val:
                    w = val
                elif tag == 257 and val:
                    h = val
            if w and h:
                return w, h
    except Exception:
        return None
    return None


class DocError(Exception):
    """读不了，消息直接给用户看。"""


# ==========================================================================
# 入口
# ==========================================================================

def extract(name, data):
    """name 只用来判断类型和猜标题，data 是文件原始字节。"""
    name = (name or "").strip()
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    stem = name.rsplit(".", 1)[0] if "." in name else name

    if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise DocError("这是老版 .doc（Word 97-2003），本工具读不了。"
                       "请在 Word 里「另存为 → .docx」再上传。")
    if ext in ("docx", "doc") and data[:2] != b"PK":
        raise DocError("这个文件不是有效的 .docx（Word 2007 之后的格式）。"
                       "如果它其实是 .doc，请先另存为 .docx。")
    if ext == "pdf" and data[:4] != b"%PDF":
        raise DocError("这个文件不是有效的 PDF，可能在传输中损坏了。")
    if ext in IMG_EXT and not image_kind(data):
        raise DocError("这个文件不是有效的图片（扩展名对，内容对不上），可能传坏了。")

    info = {}
    if image_kind(data):
        text, info = ocr_image(data)
        kind, title, heads = "image", stem, []
    elif data[:5] == b"%PDF-":
        text, meta = pdf_text(data)
        info = {k: v for k, v in meta.items() if k != "title"}
        kind, title, heads = "pdf", meta.get("title") or stem, []
    elif data[:2] == b"PK":
        text, title, heads = docx_text(data)
        kind = "docx"
        title = title or stem
    elif ext in ("txt", "md", "markdown"):
        text, title, kind, heads = plain_text(data), stem, "text", []
    else:
        # 没后缀就按内容猜
        if data[:2] == b"PK":
            text, title, heads = docx_text(data)
            kind, title = "docx", title or stem
        else:
            text, title, kind, heads = plain_text(data), stem, "text", []

    text = _tidy(text)
    if not text.strip():
        raise DocError("这个文件里没抽到文字。如果它是扫描件或图片，需要 OCR 才能读。")

    out = {
        "text": text[:MAX_CHARS],
        "kind": kind,
        "title": _clean_title(title),
        "headings": [h[:60] for h in heads[:40]],
        "chars": len(text),
        "truncated": len(text) > MAX_CHARS,
    }
    out.update(info)
    return out


# ==========================================================================
# 纯文本
# ==========================================================================

def plain_text(data):
    for enc in ("utf-8-sig", "utf-8", "gb18030", "big5"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("latin-1", "replace")


# ==========================================================================
# .docx
# ==========================================================================

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
HEADING_RE = re.compile(
    r"(?i)(heading|title|subtitle|标题|副标题|小标题)\s*[0-9一二三四五六七八九十]*")


def _inline(node):
    """一个段落里所有可见字符。w:t 是文字，w:tab/w:br 是制表与换行。"""
    out = []
    for n in node.iter():
        if n.tag == W + "t":
            out.append(n.text or "")
        elif n.tag == W + "tab":
            out.append("\t")
        elif n.tag in (W + "br", W + "cr"):
            out.append("\n")
    return "".join(out)


def _docx_styles(z):
    """styleId -> 样式名。中文 Word 把 Heading 1 存成 styleId="1"、name="heading 1"，
    所以必须查 styles.xml，不能只看 id。"""
    names = {}
    try:
        root = ET.fromstring(_zip_read(z, "word/styles.xml"))
    except (KeyError, ET.ParseError, DocError):
        return names
    for st in root.iter(W + "style"):
        sid = st.get(W + "styleId") or ""
        nm = st.find(W + "name")
        names[sid] = ((nm.get(W + "val") if nm is not None else "") or sid)
    return names


def docx_text(data):
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        xml = _zip_read(z, "word/document.xml")
    except zipfile.BadZipFile:
        raise DocError("这个文件不是有效的 .docx，可能在传输中损坏了。")
    except KeyError:
        raise DocError("这个压缩包里没有 Word 正文，可能不是 Word 文档。")

    styles = _docx_styles(z)
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        raise DocError("Word 正文的 XML 解析失败，文件可能不完整。")

    body = root.find(W + "body")
    if body is None:
        raise DocError("Word 正文是空的。")

    lines, title, heads = [], "", []

    def push(t, heading=False):
        nonlocal title
        t = (t or "").strip()
        if not t:
            return
        if heading:
            heads.append(t)
            if not title:
                title = t
        lines.append(t)

    for el in body:
        if el.tag == W + "p":
            sid = ""
            ps = el.find(f"{W}pPr/{W}pStyle")
            if ps is not None:
                sid = ps.get(W + "val") or ""
            head = bool(HEADING_RE.search(styles.get(sid, sid) or sid)) or bool(
                HEADING_RE.search(sid))
            for piece in _inline(el).split("\n"):
                push(piece, head)
        elif el.tag == W + "tbl":
            # 表格拍平成 "参数 | 设置 | 备注"，doc 模式会在解析时把每行转成参数
            for tr in el.findall(W + "tr"):
                cells = []
                for tc in tr.findall(W + "tc"):
                    cells.append(" ".join(
                        _inline(p).strip() for p in tc.findall(W + "p")).strip())
                while cells and not cells[-1]:
                    cells.pop()
                if any(cells):
                    push(" | ".join(cells))
    return "\n".join(lines), title, heads


# ==========================================================================
# .pdf —— 手写解析器
# ==========================================================================

WS = b"\x00\t\n\x0c\r "
DELIM = b"()<>[]{}/%"
_ESC = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f",
        b"(": b"(", b")": b")", b"\\": b"\\"}


class _Lexer:
    """PDF 对象语法的最小子集。只用来读字典，不做渲染。"""

    def __init__(self, s, pos=0):
        self.s, self.i = s, pos

    def skip(self):
        s = self.s
        while self.i < len(s):
            c = s[self.i:self.i + 1]
            if c in WS:
                self.i += 1
            elif c == b"%":
                while self.i < len(s) and s[self.i:self.i + 1] not in b"\r\n":
                    self.i += 1
            else:
                break

    def value(self, depth=0):
        self.skip()
        s, i = self.s, self.i
        if i >= len(s):
            return None
        if s.startswith(b"<<", i):
            self.i = i + 2
            d = {}
            while True:
                self.skip()
                if self.i >= len(s) or s.startswith(b">>", self.i):
                    self.i = min(self.i + 2, len(s))
                    return d
                k = self.value(depth + 1)
                if not isinstance(k, str):
                    self.i += 1
                    continue
                d[k] = self.value(depth + 1)
        if s[i:i + 1] == b"[":
            self.i = i + 1
            arr = []
            while True:
                self.skip()
                if self.i >= len(s):
                    return arr
                if s[self.i:self.i + 1] == b"]":
                    self.i += 1
                    return arr
                before = self.i
                arr.append(self.value(depth + 1))
                if self.i == before:
                    self.i += 1
        if s[i:i + 1] == b"<":
            j = s.find(b">", i)
            if j < 0:
                self.i = len(s)
                return b""
            hexs = re.sub(rb"[^0-9A-Fa-f]", b"", s[i + 1:j])
            if len(hexs) % 2:
                hexs += b"0"
            self.i = j + 1
            return bytes.fromhex(hexs.decode("ascii", "ignore"))
        if s[i:i + 1] == b"(":
            return self._literal()
        if s[i:i + 1] == b"/":
            j = i + 1
            while j < len(s) and s[j:j + 1] not in WS and s[j:j + 1] not in DELIM:
                j += 1
            self.i = j
            return s[i + 1:j].decode("latin-1")
        j = i
        while j < len(s) and s[j:j + 1] not in WS and s[j:j + 1] not in DELIM:
            j += 1
        tok = s[i:j]
        if not tok:
            self.i = i + 1
            return None
        self.i = j
        try:
            num = float(tok)
        except ValueError:
            # true / false / null / 未知关键字
            return tok.decode("latin-1")
        # 看后面是不是 "n n R" 的间接引用
        save = self.i
        self.skip()
        nxt = _Lexer(self.s, self.i)
        gen = nxt.value(depth + 1)
        if isinstance(gen, float):
            nxt.skip()
            if self.s[nxt.i:nxt.i + 1] == b"R":
                self.i = nxt.i + 1
                return ("ref", int(num))
        self.i = save
        return num

    def _literal(self):
        s = self.s
        i = self.i + 1
        out = bytearray()
        depth = 1
        while i < len(s):
            c = s[i:i + 1]
            if c == b"\\":
                n = s[i + 1:i + 2]
                if n in _ESC:
                    out += _ESC[n]
                    i += 2
                    continue
                if n.isdigit():
                    m = re.match(rb"[0-7]{1,3}", s[i + 1:i + 4])
                    out.append(int(m.group(0), 8) & 0xFF)
                    i += 1 + len(m.group(0))
                    continue
                if n in (b"\n", b"\r"):
                    i += 2
                    continue
                i += 1
                continue
            if c == b"(":
                depth += 1
            elif c == b")":
                depth -= 1
                if depth == 0:
                    self.i = i + 1
                    return bytes(out)
            out += c
            i += 1
        self.i = len(s)
        return bytes(out)


class PDF:
    """够用就好的 PDF 读取器：找对象、解流、走页树、取文字。"""

    def __init__(self, data):
        self.data = data
        self.raw = {}
        self.cache = {}
        self._scan()

    # ---- 对象表 ----
    def _scan(self):
        cursor = 0
        count = 0
        for m in re.finditer(rb"(?<![0-9])(\d+)\s+(\d+)\s+obj\b", self.data):
            if m.start() < cursor:
                continue
            if count >= MAX_PDF_OBJECTS:
                break
            num = int(m.group(1))
            if num > 10_000_000:
                continue
            start = m.end()
            end = self.data.find(b"endobj", start)
            if end < 0:
                # 后面不会再有合法对象了；不要对每个 marker 重复扫到 EOF。
                break
            if end - start > 8_000_000:
                continue
            body = self.data[start:end]
            if b" obj" in body[:200]:        # 说明匹配落在上一段正文里，不是真对象
                continue
            self.raw[num] = body
            count += 1
            cursor = end + 6
        # PDF 1.5+ 会把对象压进对象流里（Word 导出的 PDF 常见）
        for num in list(self.raw)[:MAX_PDF_OBJECTS]:
            body = self.raw[num]
            if b"/ObjStm" in body[:600]:
                try:
                    self._expand_objstm(body)
                except Exception:
                    pass

    def _expand_objstm(self, body):
        head = self.dict_of(body)
        n, first = head.get("N"), head.get("First")
        if not isinstance(n, float) or not isinstance(first, float):
            return
        raw = self.stream(body)
        if not raw:
            return
        n, first = int(n), int(first)
        n = min(n, MAX_PDF_OBJECTS)
        nums = re.findall(rb"\d+", raw[:first])
        pairs = [(int(nums[i]), int(nums[i + 1]))
                 for i in range(0, min(len(nums) - 1, n * 2), 2)]
        for idx, (onum, off) in enumerate(pairs):
            start = first + off
            end = first + pairs[idx + 1][1] if idx + 1 < len(pairs) else len(raw)
            if onum not in self.raw:
                self.raw[onum] = raw[start:end]

    def dict_of(self, body):
        try:
            v = _Lexer(body).value()
        except Exception:
            return {}
        return v if isinstance(v, dict) else {}

    def obj(self, ref):
        """间接引用 → 字典（带缓存）。"""
        if isinstance(ref, tuple) and ref[0] == "ref":
            num = ref[1]
            if num in self.cache:
                return self.cache[num]
            body = self.raw.get(num)
            d = self.dict_of(body) if body else {}
            self.cache[num] = d
            return d
        return ref if isinstance(ref, dict) else {}

    def number(self, num):
        """直接取一个对象的值（/Length 这种间接整数）。"""
        body = self.raw.get(num)
        if not body:
            return None
        try:
            v = _Lexer(body).value()
        except Exception:
            return None
        return v if isinstance(v, float) else None

    def stream(self, body):
        """取流并解压。目前只认 FlateDecode——绝大多数 PDF 的正文都用它。"""
        i = body.find(b"stream")
        if i < 0:
            return b""
        j = i + 6
        if body[j:j + 2] == b"\r\n":
            j += 2
        elif body[j:j + 1] in (b"\r", b"\n"):
            j += 1
        length = None
        m = re.search(rb"/Length\s+(\d+)\s+\d+\s+R", body[:i])
        if m:
            length = self.number(int(m.group(1)))
            length = int(length) if length else None
        if length is None:
            m = re.search(rb"/Length\s+(\d+)(?![\d\s]*\d+\s+R)", body[:i])
            if m:
                length = int(m.group(1))
        if length and 0 < length <= len(body) - j:
            raw = body[j:j + length]
        else:
            k = body.find(b"endstream", j)
            raw = body[j:k if k > 0 else len(body)]
        if b"/FlateDecode" in body[:i]:
            return _pdf_decompress(raw)
        if b"/Filter" in body[:i]:
            return b""      # 其它滤镜（LZW/ASCII85…）暂不支持
        return raw

    # ---- 页树 ----
    def pages(self):
        root = None
        for num, body in self.raw.items():
            if b"/Catalog" in body[:400]:
                root = self.obj(("ref", num))
                break
        out = []

        def walk(node, depth=0):
            if depth > 40 or len(out) >= MAX_PAGES:
                return
            d = self.obj(node)
            if not d:
                return
            if d.get("Type") == "Page":
                out.append(d)
                return
            for kid in (d.get("Kids") or []):
                walk(kid, depth + 1)

        if root:
            walk(root.get("Pages"))
        if not out:      # 页树坏了就直接按对象号抓 /Type /Page
            for num in sorted(self.raw):
                d = self.obj(("ref", num))
                if d.get("Type") == "Page":
                    out.append(d)
        return out[:MAX_PAGES]

    def resources(self, page):
        d, depth = page, 0
        while d and depth < 20:
            if d.get("Resources"):
                return self.obj(d["Resources"])
            d = self.obj(d.get("Parent"))
            depth += 1
        return {}

    def contents(self, page):
        c = page.get("Contents")
        refs = c if isinstance(c, list) else [c]
        out = b""
        for r in refs:
            body = self.raw.get(r[1]) if isinstance(r, tuple) else None
            if body:
                out += self.stream(body) + b"\n"
        return out

    # ---- 字体 ----
    def font(self, fdict):
        """返回 (code→unicode 映射, 每字符字节数)。"""
        cmap, nbytes = {}, 1
        tu = fdict.get("ToUnicode")
        if isinstance(tu, tuple) and tu[1] in self.raw:
            try:
                cmap = self._cmap(self.stream(self.raw[tu[1]]))
            except Exception:
                cmap = {}
        if fdict.get("Subtype") == "Type0" or fdict.get("Encoding") == "Identity-H":
            nbytes = 2
        if not cmap and nbytes == 1:
            cmap = {i: bytes([i]).decode("cp1252", "replace") for i in range(32, 256)}
        return cmap, nbytes

    @staticmethod
    def _cmap(raw):
        txt = raw[:MAX_CMAP_BYTES].decode("latin-1", "ignore")
        out = {}

        def uni(h):
            h = re.sub(r"[^0-9A-Fa-f]", "", h)
            if len(h) % 2:
                h += "0"
            try:
                return bytes.fromhex(h).decode("utf-16-be", "ignore")
            except ValueError:
                return ""

        for block in re.findall(r"beginbfchar(.*?)endbfchar", txt, re.S):
            for src, dst in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>", block):
                out[int(src, 16)] = uni(dst)
        for block in re.findall(r"beginbfrange(.*?)endbfrange", txt, re.S):
            for m in re.finditer(
                    r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]*>|\[[^\]]*\])",
                    block):
                lo, hi = int(m.group(1), 16), int(m.group(2), 16)
                dst = m.group(3)
                if dst.startswith("["):
                    for k, h in enumerate(re.findall(r"<([0-9A-Fa-f]*)>", dst)):
                        if lo + k > hi:
                            break
                        out[lo + k] = uni(h)
                else:
                    base = uni(dst[1:-1])
                    for k in range(min(hi - lo + 1, 512)):
                        out[lo + k] = _shift(base, k)
        return out

    # ---- 正文 ----
    def page_text(self, page):
        resources = self.resources(page)
        fonts = resources.get("Font") or {}
        font_cache = {}
        content = self.contents(page)
        if not content:
            return ""
        lines, buf = [], []
        font, nbytes = {}, 1
        line_x = line_y = 0.0        # 行矩阵（Td / Tm 定位到这里）
        adv = 0.0                    # 这一行里已经排了多少宽度
        size = 10.0
        prev_end = None              # 上一段文字的右边界
        stack = []

        def flush():
            nonlocal prev_end, adv
            line = "".join(buf).strip()
            if line:
                lines.append(line)
            buf.clear()
            prev_end = None
            adv = 0.0

        def show(bs):
            nonlocal adv, prev_end
            if not bs:
                return
            if nbytes == 2:
                codes = [(bs[i] << 8) | (bs[i + 1] if i + 1 < len(bs) else 0)
                         for i in range(0, len(bs) - 1, 2)]
            else:
                codes = list(bs)
            s = "".join(font.get(c, "") for c in codes)
            if not s:
                return
            x = line_x + adv
            if prev_end is not None:
                gap = x - prev_end
                # 明显空出来 = 换列（表格），补制表符；轻微空档 = 词间距。
                # 正文里真正的空格通常是独立字符，早就进来了，所以门槛可以高一点。
                if gap > size * 1.2:
                    if buf and not buf[-1].isspace():
                        buf.append("\t")
                elif gap > size * 0.5:
                    if buf and not buf[-1].isspace():
                        buf.append(" ")
            buf.append(s)
            adv += sum(_char_w(c, size) for c in s)
            prev_end = x + sum(_char_w(c, size) for c in s)

        for kind, val in _content_tokens(content):
            if kind != "op":
                stack.append(val)
                continue
            op = val
            if op == "BI":                      # 内联图片，跳过二进制
                stack.clear()
                continue
            if op == "Tf" and len(stack) >= 2:
                name = stack[-2]
                if isinstance(stack[-1], float):
                    size = stack[-1] or 10.0
                if name not in font_cache:
                    font_cache[name] = self.font(self.obj(fonts.get(name)))
                font, nbytes = font_cache[name]
            elif op in ("Td", "TD") and len(stack) >= 2:
                tx = stack[-2] if isinstance(stack[-2], float) else 0.0
                ty = stack[-1] if isinstance(stack[-1], float) else 0.0
                if abs(ty) > 0.5:
                    flush()
                line_x += tx
                line_y += ty
                adv = 0.0
            elif op == "Tm" and len(stack) >= 6:
                e = stack[-2] if isinstance(stack[-2], float) else None
                f = stack[-1] if isinstance(stack[-1], float) else None
                if f is not None and abs(f - line_y) > 0.5:
                    flush()
                if e is not None:
                    line_x = e
                if f is not None:
                    line_y = f
                adv = 0.0
            elif op == "T*":
                flush()
            elif op in ("Tj", "'", '"'):
                if op in ("'", '"'):
                    flush()
                if stack and isinstance(stack[-1], bytes):
                    show(stack[-1])
            elif op == "TJ":
                arr = stack[-1] if stack and isinstance(stack[-1], list) else []
                for item in arr:
                    if isinstance(item, bytes):
                        show(item)
                    # 数组里的数字是字距，不是空格：真正的空格在字符串里，别重复补
            elif op == "ET":
                # 不能在这里 flush：Chrome / Word 常把一个列表符号「1.」和它后面的
                # 正文拆成两个独立的文本对象，flush 会把它们断成两行。
                pass
            stack.clear()
        flush()
        return "\n".join(lines)


def _shift(s, k):
    if not s:
        return ""
    return s[:-1] + chr(ord(s[-1]) + k)


# Helvetica 标准字宽（1/1000 em，ASCII 32..126）。用它估算一段文字排了多宽，
# 才能判断两段文字之间是「字间距」还是「换列了」。估不准就会把 mg/mL 拆成 m g/mL。
_W95 = [
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
    556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
    1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
    667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
    333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
    556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
]


def _char_w(c, size):
    o = ord(c)
    if 32 <= o <= 126:
        return _W95[o - 32] / 1000.0 * size
    if o >= 0x2E80 or o in (0x2018, 0x2019, 0x201C, 0x201D, 0x2026, 0x2014):
        return size                    # 汉字与全角标点：一个 em
    return size * 0.55


def _content_tokens(s):
    """内容流 → (op, 名称) / ('val', 值)。内联图片直接跳过。"""
    lex = _Lexer(s)
    while True:
        lex.skip()
        i = lex.i
        if i >= len(s):
            return
        c = s[i:i + 1]
        if c == b"[":
            yield "val", lex.value()
            continue
        if c in (b"(", b"<"):
            yield "val", lex.value()
            continue
        if c == b"/":
            yield "val", lex.value()
            continue
        if c == b"%":
            lex.i += 1
            continue
        j = i
        while j < len(s) and s[j:j + 1] not in WS and s[j:j + 1] not in DELIM:
            j += 1
        if j == i:
            lex.i = i + 1
            continue
        tok = s[i:j]
        lex.i = j
        try:
            yield "val", float(tok)
            continue
        except ValueError:
            pass
        word = tok.decode("latin-1")
        if word == "BI":                    # 内联图像：跳到 EI
            k = s.find(b"EI", j)
            lex.i = len(s) if k < 0 else k + 2
            yield "op", "BI"
            continue
        yield "op", word


def pdf_text(data):
    if not data.startswith(b"%PDF"):
        raise DocError("这不是一个 PDF 文件。")
    if re.search(rb"/Encrypt\s", data[:4096]) or b"/Encrypt" in data[:4096]:
        raise DocError("这个 PDF 加密了，读不了。请先用 PDF 阅读器「另存为」一份无密码的。")

    p = PDF(data)
    pages = p.pages()
    chunks, empty = [], 0
    total = 0
    for pg in pages:
        try:
            t = p.page_text(pg)
        except Exception:
            t = ""
        if t.strip():
            chunks.append(t)
            total += len(t)
        else:
            empty += 1
        if total >= MAX_CHARS:
            break

    info = {"pages": len(pages), "empty_pages": empty}
    if not chunks:
        raise DocError("这份 PDF 没有文字层（是扫描件或纯图片），需要 OCR 才能读。")
    if empty:
        info["warn"] = f"有 {empty} 页没有文字层（可能是扫描页），那几页要手工补。"
    return "\n".join(chunks), dict(info, title=_guess_pdf_title(chunks))


DATEISH = re.compile(r"^[\d\s/:\-.年月日上下午APMapm]{4,}$")
URLISH = re.compile(r"^(?:file|https?):|^www\.", re.I)


def _guess_pdf_title(chunks):
    """标题多半在第一段里，但页眉/页码/URL 会抢在前面，挨个试。"""
    for line in (chunks[0].split("\n") if chunks else [])[:6]:
        t = line.strip()
        if not (2 <= len(t) <= 40):
            continue
        if DATEISH.match(t) or URLISH.match(t) or re.fullmatch(r"[\d\s/|]+", t):
            continue
        if re.match(r"^\s*\d+\s*[.、)）]", t):      # "1. 取单只成蚊…" 是步骤不是标题
            continue
        return t
    return ""


# ==========================================================================
# 图片 → 文字（可选：装了 RapidOCR 才启用）
# ==========================================================================
# RapidOCR 跑的就是 PaddleOCR 那套 PP-OCR 模型，也是 Umi-OCR 背后的引擎之一。
# 装在同一个进程里，不用另开程序、不用占端口；没装的时候就报一句人话。

IMG_EXT = ("jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "gif", "heic", "heif")

_ocr_lock = threading.Lock()
_ocr_infer = threading.Lock()      # onnxruntime 会话不保证线程安全，串行推理
_ocr_engine = None


def image_kind(data):
    """按文件头认图片，不信扩展名。"""
    if data[:3] == b"\xff\xd8\xff":
        return "jpeg"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "webp"
    if data[:2] == b"BM":
        return "bmp"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return "tiff"
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if data[4:8] == b"ftyp" and data[8:12] in (b"heic", b"heix", b"hevc", b"mif1", b"msf1"):
        return "heic"
    return ""


def _ocr_module():
    """找到就返回模块。两个包名都认（新包 rapidocr，老包 rapidocr_onnxruntime）。"""
    for name in ("rapidocr", "rapidocr_onnxruntime"):
        try:
            return importlib.import_module(name)
        except Exception:
            continue
    return None


def ocr_available():
    """装没装本机 OCR。只查模块，不加载模型，毫秒级。"""
    return _ocr_module() is not None


def _engine():
    global _ocr_engine
    if _ocr_engine is not None:
        return _ocr_engine
    with _ocr_lock:
        if _ocr_engine is not None:
            return _ocr_engine
        mod = _ocr_module()
        if mod is None:
            raise DocError("这台电脑没装本机 OCR 引擎。装上就能认扫描件和照片："
                           "pip install rapidocr onnxruntime")
        try:
            _ocr_engine = mod.RapidOCR()
        except Exception as e:
            raise DocError("本机 OCR 引擎起不来：" + str(e)[:120])
    return _ocr_engine


def _run(engine, data):
    """图片交给引擎。各版本对字节流的支持不一样，逐级退让。"""
    try:
        return engine(data)
    except Exception as first:
        try:
            from PIL import Image
            import numpy as np
            img = Image.open(io.BytesIO(data)).convert("RGB")
            return engine(np.array(img))
        except Exception:
            raise first


def _items(out):
    """统一不同版本的返回结构 → [(文字, 置信度, 框)]。

    v3：对象，带 .txts/.scores/.boxes
    v1：([ [box, text, score], ... ], elapse)
    """
    items = []
    if hasattr(out, "txts"):
        txts = list(getattr(out, "txts", None) or [])
        scores = list(getattr(out, "scores", None) or [])
        boxes = getattr(out, "boxes", None)
        for i, t in enumerate(txts):
            box = None
            try:
                if boxes is not None and i < len(boxes):
                    box = [[float(p[0]), float(p[1])] for p in boxes[i]]
            except Exception:
                box = None
            items.append((str(t or ""), scores[i] if i < len(scores) else 1.0, box))
        return items
    rows = out[0] if isinstance(out, tuple) and out else (out if isinstance(out, list) else [])
    for r in rows or []:
        if not isinstance(r, (list, tuple)) or len(r) < 2:
            continue
        box = None
        try:
            box = [[float(p[0]), float(p[1])] for p in r[0]]
        except Exception:
            box = None
        items.append((str(r[1] or ""), r[2] if len(r) > 2 else 1.0, box))
    return items


def _texts(out):
    """只要文字（低置信度丢掉），保留给旧调用方。"""
    return [t.strip() for t, sc, _ in _items(out)
            if t and t.strip() and _score(sc) >= 0.3]


def _score(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 1.0


def _lines(items):
    """把检测框拼成「视觉行」，并尽量还原表格。

    OCR 是按框返回的：一张参数表会拆成「参数」「设置」「退火温度」「58℃」…
    直接一行一条会把表格打散。这里按 y 聚行、按 x 排序；**只有当相邻两行的
    列起点也对得齐**时才用制表符连（真表格），否则只补空格——避免把一行
    被切开的普通步骤误判成表格。

    照片常常是歪的：先估一个整体斜率，把所有框投影到水平轴上再聚行，
    否则倾斜量会被算进字高，容差撑大，相邻两行会粘在一起。
    """
    good = [(t.strip(), _score(s), b) for t, s, b in items if t and t.strip()]
    good = [g for g in good if g[1] >= 0.3]
    if not good:
        return []
    if any(b is None for _, _, b in good):
        return [t for t, _, _ in good]          # 没有坐标就只能一行一条

    def bounds(b):
        xs = [p[0] for p in b]
        ys = [p[1] for p in b]
        return min(xs), min(ys), max(xs), max(ys)

    def height(b):
        """左边的上下两点之间的距离 —— 真正的字高，不含倾斜。"""
        try:
            return abs(b[3][1] - b[0][1]) or 10.0
        except IndexError:
            return abs(b[2][1] - b[0][1]) or 10.0

    # 整体斜率：所有框的 TL→TR 斜率取中位数（盒子顺序是 TL,TR,BR,BL）
    slopes = []
    for _, _, b in good:
        try:
            dx = b[1][0] - b[0][0]
            dy = b[1][1] - b[0][1]
            if abs(dx) >= 1.0:
                slopes.append(dy / dx)
        except (IndexError, TypeError):
            pass
    slopes.sort()
    slope = slopes[len(slopes) // 2] if slopes else 0.0
    if abs(slope) > 0.35:                       # 太陡就不是"歪了一点"，别硬掰
        slope = 0.0

    placed = []
    for t, _, b in good:
        x0, y0, x1, y1 = bounds(b)
        xc, yc = (x0 + x1) / 2.0, (y0 + y1) / 2.0
        placed.append({"t": t, "x0": x0, "x1": x1, "h": height(b),
                       "y": yc - slope * xc})

    placed.sort(key=lambda p: (p["y"], p["x0"]))
    groups, cur = [], [placed[0]]
    for it in placed[1:]:
        prev = cur[-1]
        tol = max(prev["h"], it["h"]) * 0.6
        if abs(it["y"] - prev["y"]) <= tol:
            cur.append(it)
        else:
            groups.append(cur)
            cur = [it]
    groups.append(cur)

    rows = []
    for g in groups:
        g.sort(key=lambda p: p["x0"])
        rows.append(g)

    def aligned(a, b):
        """两行前两列的起点是否对齐——对得上才可能是同一张表。"""
        if len(a) < 2 or len(b) < 2:
            return False
        for i in range(min(len(a), len(b), 2)):
            if abs(a[i]["x0"] - b[i]["x0"]) > max(a[i]["h"], b[i]["h"]) * 1.2:
                return False
        return True

    table = set()
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            if aligned(rows[i], rows[j]):
                table.add(i)
                table.add(j)

    lines = []
    for idx, segs in enumerate(rows):
        if idx in table:
            line = "\t".join(s["t"] for s in segs)
        else:
            parts, prev_x1 = [], None
            for s in segs:
                if prev_x1 is not None and (s["x0"] - prev_x1) > s["h"] * 0.3:
                    parts.append(" ")
                parts.append(s["t"])
                prev_x1 = s["x1"]
            line = "".join(parts).strip()
        if line:
            lines.append(line)
    return lines


def ocr_image(data):
    """图片字节 → (文本, 元信息)。没装引擎抛 DocError。"""
    kind = image_kind(data)
    if kind == "heic":
        raise DocError("iPhone 的 HEIC 图片读不了。请在相册里「存储为 JPEG」，"
                       "或者直接截图再传。")
    dims = _image_pixels(data, kind)
    if not dims or dims[0] <= 0 or dims[1] <= 0:
        raise DocError("读不出这张图片的尺寸，已拒绝处理；请换 JPEG/PNG。")
    if dims[0] * dims[1] > MAX_IMAGE_PIXELS:
        raise DocError("图片像素太大（%d×%d），请压缩或缩小后再传。" % dims)
    engine = _engine()
    t0 = time.time()
    try:
        with _ocr_infer:
            out = _run(engine, data)
    except DocError:
        raise
    except Exception as e:
        raise DocError("图片识别失败：" + str(e)[:100])

    lines = _lines(_items(out))
    if not lines:
        raise DocError("这张图里没认出文字。换一张更清楚、更正的照片试试，"
                       "或者在设置里改用大模型识别。")
    text = "\n".join(lines)
    info = {"engine": "local", "elapsed": round(time.time() - t0, 1),
            "blocks": len(lines)}
    guess = _guess_pdf_title([text])
    if guess:
        info["title"] = guess
    return text, info


# ==========================================================================
# 收尾
# ==========================================================================

def _tidy(text):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\u3000", " ").replace("\xa0", " ")
    lines = []
    for ln in text.split("\n"):
        ln = re.sub(r"[ \t]+$", "", ln)
        if not ln.strip():
            if lines and lines[-1] != "":
                lines.append("")
            continue
        lines.append(ln.strip())
    return "\n".join(lines).strip()


def _clean_title(t):
    t = re.sub(r"\s+", " ", (t or "")).strip()
    return t[:40]


if __name__ == "__main__":
    import sys
    path = sys.argv[1]
    with open(path, "rb") as f:
        d = f.read()
    r = extract(path.replace("\\", "/").rsplit("/", 1)[-1], d)
    print("kind:", r["kind"], "chars:", r["chars"], "title:", r["title"],
          "pages:", r.get("pages"), "warn:", r.get("warn"))
    print("-" * 60)
    print(r["text"][:1500])
