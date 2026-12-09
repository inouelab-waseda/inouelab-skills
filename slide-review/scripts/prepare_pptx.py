#!/usr/bin/env python3
"""PowerPoint ファイルをレビューできる形に整える。

    python3 prepare_pptx.py <slides.pptx> [--outdir DIR] [--no-render]

やること:

1. pptx の XML から、ページごとのタイトル・本文（箇条書きの段）・表・ノート・
   非表示スライド・アニメーション・明示指定されたフォント / 文字サイズ / 行間を
   抜き出し、Markdown で標準出力に書く
2. LibreOffice があれば PDF に変換し、poppler (pdftoppm) があればページごとの
   PNG も作る。出力先のパスを 1. の末尾に書く

標準ライブラリだけで動く（Python 3.8 以降）。.ppt / .odp など OOXML でない形式は、
LibreOffice があれば先に .pptx へ変換してから読む。
"""

import argparse
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
}
ANIMATION_CLASSES = {"entr", "exit", "emph", "path"}
# 日付・ページ番号・フッターは全ページに同じ形で出るだけなので、本文として拾わない。
# フッターの文言だけは概要に1回出す
SKIP_PLACEHOLDERS = {"dt", "sldNum", "ftr"}
OOXML_EXT = {".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm"}
CONVERTIBLE_EXT = {".ppt", ".pps", ".pot", ".odp"}
EMU_PER_CM = 360000


def q(tag: str) -> str:
    """'a:t' -> '{namespace}t'"""
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


# --- パッケージ（zip）の読み出し -------------------------------------------


class Package:
    def __init__(self, path: Path):
        self.zip = zipfile.ZipFile(str(path))
        self.names = set(self.zip.namelist())

    def xml(self, part: str):
        if part not in self.names:
            return None
        return ET.fromstring(self.zip.read(part))

    def rels(self, part: str):
        """part の関係を [(type の末尾, 解決済みの part 名)] で返す。"""
        d, base = posixpath.split(part)
        root = self.xml(posixpath.join(d, "_rels", base + ".rels"))
        if root is None:
            return []
        out = []
        for rel in root.findall("pr:Relationship", NS):
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            if target.startswith("/"):
                resolved = target.lstrip("/")
            else:
                resolved = posixpath.normpath(posixpath.join(d, target))
            out.append((rel.get("Type", "").rsplit("/", 1)[-1], rel.get("Id"), resolved))
        return out

    def rel_target(self, part: str, kind: str):
        for k, _, target in self.rels(part):
            if k == kind:
                return target
        return None


# --- テキストの抜き出し ----------------------------------------------------


def walk(el):
    """mc:Fallback を飛ばして要素をたどる（Choice と二重に拾わないため）。"""
    yield el
    for child in el:
        if child.tag == q("mc:Fallback"):
            continue
        yield from walk(child)


def paragraph_text(p) -> str:
    """段落の文字列。数式（a14:m）は中の文字を $...$ で囲んで残す。"""
    parts = []

    def visit(el):
        if el.tag == q("mc:Fallback"):
            return  # 数式の代替画像など。Choice 側と二重に拾わない
        if el.tag == q("a14:m"):
            math = "".join(t.text or "" for t in el.iter(q("m:t"))).strip()
            if math:
                parts.append("$%s$" % math)
            return
        if el.tag == q("a:t") and el.text:
            parts.append(el.text)
        elif el.tag == q("a:br"):
            parts.append("\n")
        for child in el:
            visit(child)

    visit(p)
    return "".join(parts).strip()


def text_body(body):
    """a:txBody / p:txBody から [(段, テキスト)] を返す。空段落は除く。"""
    out = []
    for p in body.findall("a:p", NS):
        text = paragraph_text(p)
        if not text:
            continue
        ppr = p.find("a:pPr", NS)
        lvl = int(ppr.get("lvl", "0")) if ppr is not None else 0
        out.append((lvl, text))
    return out


def placeholder_type(sp):
    ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
    if ph is None:
        return None
    return ph.get("type", "body")


def table_rows(tbl):
    rows = []
    for tr in tbl.findall("a:tr", NS):
        cells = []
        for tc in tr.findall("a:tc", NS):
            body = tc.find("a:txBody", NS)
            cell = " / ".join(t for _, t in text_body(body)) if body is not None else ""
            cells.append(cell.replace("\n", " ").replace("|", "\\|"))
        rows.append(cells)
    return rows


# --- スライド ------------------------------------------------------------


class Slide:
    def __init__(self, number, part, root, layout_name):
        self.number = number
        self.part = part
        self.hidden = root.get("show") in ("0", "false")  # xsd:boolean
        self.layout = layout_name
        self.title = None
        self.blocks = []  # ("text", [(lvl, text)]) / ("table", rows)
        self.pictures = 0
        self.charts = 0
        self.diagrams = 0
        self.has_math = False
        self.animations = 0
        self.transition = root.find("p:transition", NS) is not None
        self.fonts = set()
        self.sizes = set()
        self.line_spacings = set()
        self.notes = []
        self.footers = []
        self._read(root)

    def _read(self, root):
        tree = root.find("p:cSld/p:spTree", NS)
        if tree is None:
            return
        for el in walk(tree):
            tag = el.tag
            if tag == q("p:sp"):
                body = el.find("p:txBody", NS)
                if body is None:
                    continue
                paras = text_body(body)
                if not paras:
                    continue
                ph = placeholder_type(el)
                if ph in SKIP_PLACEHOLDERS:
                    if ph == "ftr":
                        self.footers.append(" ".join(t for _, t in paras))
                    continue
                if self.title is None and placeholder_type(el) in ("title", "ctrTitle"):
                    self.title = " ".join(t for _, t in paras).replace("\n", " ")
                else:
                    self.blocks.append(("text", paras))
            elif tag == q("a:tbl"):
                self.blocks.append(("table", table_rows(el)))
            elif tag == q("p:pic"):
                self.pictures += 1
            elif tag == q("a:graphicData"):
                uri = el.get("uri", "")
                if uri.endswith("/chart"):
                    self.charts += 1
                elif uri.endswith("/diagram"):
                    self.diagrams += 1
            elif tag in (q("m:oMath"), q("m:oMathPara")):
                self.has_math = True
            elif tag in (q("a:rPr"), q("a:defRPr")):
                if el.get("sz"):
                    self.sizes.add(int(el.get("sz")) / 100)
                for f in ("a:latin", "a:ea"):
                    face = el.find(f, NS)
                    typeface = face.get("typeface") if face is not None else None
                    # "+mn-lt" などはテーマへの参照で、書体名ではない（テーマの値は概要に出す）
                    if typeface and not typeface.startswith("+"):
                        self.fonts.add(typeface)
            elif tag == q("a:lnSpc"):
                pct = el.find("a:spcPct", NS)
                pts = el.find("a:spcPts", NS)
                if pct is not None:
                    self.line_spacings.add("%.2f" % (int(pct.get("val")) / 100000))
                elif pts is not None:
                    self.line_spacings.add("%gpt" % (int(pts.get("val")) / 100))
        timing = root.find("p:timing", NS)
        if timing is not None:
            # 動画・音声の再生（mediacall）や OLE の動作（verb）も同じ仕組みで記録されるので、
            # 登場・退場・強調・軌跡の4種類だけを数える
            self.animations = sum(
                1 for c in timing.iter(q("p:cTn")) if c.get("presetClass") in ANIMATION_CLASSES
            )


def read_notes(pkg, slide_part):
    part = pkg.rel_target(slide_part, "notesSlide")
    root = pkg.xml(part) if part else None
    if root is None:
        return []
    lines = []
    for sp in root.iter(q("p:sp")):
        if placeholder_type(sp) != "body":
            continue
        body = sp.find("p:txBody", NS)
        if body is not None:
            lines.extend(t for _, t in text_body(body))
    return lines


def theme_fonts(pkg, pres_part):
    master = pkg.rel_target(pres_part, "slideMaster")
    theme = pkg.rel_target(master, "theme") if master else None
    root = pkg.xml(theme) if theme else None
    if root is None:
        return {}
    out = {}
    for role, path in (("見出し", "majorFont"), ("本文", "minorFont")):
        f = root.find(".//a:fontScheme/a:%s" % path, NS)
        if f is None:
            continue
        faces = []
        for script in ("latin", "ea"):
            face = f.find("a:" + script, NS)
            if face is not None and face.get("typeface"):
                faces.append("%s=%s" % (script, face.get("typeface")))
        out[role] = ", ".join(faces)
    return out


def read_presentation(path: Path):
    pkg = Package(path)
    pres_part = "ppt/presentation.xml"
    pres = pkg.xml(pres_part)
    if pres is None:
        raise ValueError("ppt/presentation.xml がない。PowerPoint 形式ではない可能性がある")

    by_id = {rid: target for _, rid, target in pkg.rels(pres_part)}
    slides = []
    for i, sld in enumerate(pres.findall("p:sldIdLst/p:sldId", NS), start=1):
        part = by_id.get(sld.get(q("r:id")))
        root = pkg.xml(part) if part else None
        if root is None:
            continue
        layout_part = pkg.rel_target(part, "slideLayout")
        layout_root = pkg.xml(layout_part) if layout_part else None
        layout_name = None
        if layout_root is not None:
            csld = layout_root.find("p:cSld", NS)
            layout_name = csld.get("name") if csld is not None else None
        slide = Slide(i, part, root, layout_name)
        slide.notes = read_notes(pkg, part)
        slides.append(slide)

    size = pres.find("p:sldSz", NS)
    size_text = None
    if size is not None:
        cx, cy = int(size.get("cx")), int(size.get("cy"))
        size_text = "%.2f × %.2f cm" % (cx / EMU_PER_CM, cy / EMU_PER_CM)
    return slides, size_text, theme_fonts(pkg, pres_part)


# --- 変換（LibreOffice / poppler） ----------------------------------------


def find_soffice():
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if Path(c).is_file():
            return c
    return None


def macos_fontconfig(workdir: Path):
    """macOS 版 LibreOffice に、システムのフォントの場所を教える fonts.conf を作る。

    macOS 版 LibreOffice は fontconfig を同梱しているが設定ファイルを持たず、既定の
    /usr/local/etc/fonts/fonts.conf を探す。それがない環境（Apple Silicon の Mac など）
    ではシステムのフォントが一つも見えず、和文が描かれないまま PDF ができてしまう。
    """
    dirs = [
        "/System/Library/Fonts",
        "/System/Library/AssetsV2",  # ダウンロード型のシステムフォント
        "/Library/Fonts",
        str(Path.home() / "Library" / "Fonts"),
    ]
    # Microsoft Office は メイリオ・游ゴシック などをアプリ内に持っている
    for app in ("Microsoft PowerPoint", "Microsoft Word", "Microsoft Excel"):
        dirs.append("/Applications/%s.app/Contents/Resources/DFonts" % app)
    lines = ["<?xml version=\"1.0\"?>", "<fontconfig>"]
    for d in dirs:
        if Path(d).is_dir():
            lines.append("  <dir>%s</dir>" % d)
    lines.append("  <cachedir>%s</cachedir>" % (workdir / "fontcache"))
    lines.append("</fontconfig>")
    conf = workdir / "fonts.conf"
    conf.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return conf


def soffice_convert(soffice, src: Path, fmt: str, outdir: Path, export_filter=None) -> Path:
    """LibreOffice で src を fmt に変換し、outdir に書き出したファイルを返す。失敗は RuntimeError。"""
    # 起動中の LibreOffice とプロファイルを奪い合わないよう、専用のものを使う
    workdir = Path(tempfile.mkdtemp(prefix="slide-review-lo-"))
    profile = workdir / "profile"
    env = None
    if sys.platform == "darwin" and "FONTCONFIG_FILE" not in os.environ:
        env = dict(os.environ, FONTCONFIG_FILE=str(macos_fontconfig(workdir)))
    try:
        subprocess.run(
            [
                soffice,
                "-env:UserInstallation=" + profile.as_uri(),
                "--headless",
                "--convert-to",
                fmt + (":" + export_filter if export_filter else ""),
                "--outdir",
                str(outdir),
                str(src),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            timeout=600,
            env=env,
        )
    except subprocess.CalledProcessError as e:
        detail = (e.stderr or b"").decode("utf-8", "replace").strip().splitlines()
        raise RuntimeError("LibreOffice の変換に失敗した（終了コード %d）%s"
                           % (e.returncode, ": " + detail[-1] if detail else ""))
    except subprocess.TimeoutExpired:
        raise RuntimeError("LibreOffice の変換が 600 秒で終わらなかった")
    finally:
        shutil.rmtree(str(workdir), ignore_errors=True)
    out = outdir / (src.stem + "." + fmt)
    if not out.is_file():
        raise RuntimeError("LibreOffice が %s を出力しなかった" % out.name)
    return out


def render_pngs(pdf: Path, outdir: Path):
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        return None
    png_dir = outdir / "pages"
    png_dir.mkdir()
    subprocess.run(
        [pdftoppm, "-png", "-r", "96", str(pdf), str(png_dir / "page")],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        timeout=600,
    )
    return png_dir


# 非表示スライドも PDF に書き出す、Impress の PDF エクスポートのフィルタ指定
EXPORT_HIDDEN = 'impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'


def count_pdf_pages(pdf: Path):
    """PDF のページ数を数える。数えられなければ None。

    ページオブジェクト（/Type /Page）を数えるだけの簡易版。LibreOffice が書き出す
    PDF はページオブジェクトを圧縮しないので、これで足りる。
    """
    try:
        data = pdf.read_bytes()
    except OSError:
        return None
    n = len(re.findall(rb"/Type\s*/Page(?![A-Za-z])", data))
    return n or None


def page_map_line(slides, include_hidden, pdf_pages):
    """PDF / PNG のページ番号と p.N（非表示も含めた番号）の対応を説明する行。

    --include-hidden が効いたかは、指定ではなくできた PDF のページ数で判断する。
    LibreOffice の版によっては指定が黙って無視されるため。
    """
    visible = [s for s in slides if not s.hidden]
    if pdf_pages is None:
        if len(visible) == len(slides):
            return None
        return ("PDF のページ数を確かめられなかった。非表示スライドがあるので、"
                "PDF のページ番号は p.N とずれている可能性がある。見出しで照合してから指摘する")
    if pdf_pages == len(slides):
        if len(visible) == len(slides):
            return None
        return "PDF / PNG は非表示スライドも含む（%d ページ）。PDF のページ番号は p.N と一致する" % pdf_pages
    if pdf_pages == len(visible):
        pairs = ["%d→p.%d" % (i, s.number) for i, s in enumerate(visible, start=1)]
        note = "（--include-hidden を指定したが、この LibreOffice では効かなかった）" if include_hidden else ""
        return ("PDF / PNG は**非表示スライドを含まない**%sので、ページ番号が p.N とずれる。"
                "指摘には必ず p.N を使う。PDF のページ → スライド: %s" % (note, ", ".join(pairs)))
    return ("**PDF のページ数（%d）がスライド数（全 %d / 非表示を除くと %d）と合わない。**"
            "PDF のページと p.N の対応は不明なので、見出しで照合してから指摘する"
            % (pdf_pages, len(slides), len(visible)))


# --- 出力 ----------------------------------------------------------------


def fmt_set(values, suffix=""):
    return ", ".join(sorted("%g%s" % (v, suffix) if isinstance(v, float) else v + suffix for v in values))


def report(src, slides, size_text, fonts, render_lines):
    w = sys.stdout.write
    hidden = [s.number for s in slides if s.hidden]
    w("# %s\n\n" % src.name)
    w("- 総ページ数: %d（非表示 %d）\n" % (len(slides), len(hidden)))
    if hidden:
        w("- 非表示スライド: %s（発表では飛ばされる。ページ番号は非表示も含めて数えている）\n"
          % ", ".join("p.%d" % n for n in hidden))
    if size_text:
        w("- スライドサイズ: %s\n" % size_text)
    footers = sorted({f for s in slides for f in s.footers})
    if footers:
        w("- フッター: %s\n" % " / ".join(footers))
    for role, faces in fonts.items():
        w("- テーマの%sフォント: %s\n" % (role, faces))
    w("\n")
    w("> 本文の並びはファイル内の図形の順序で、見た目の読み順と一致しないことがある。\n")
    w("> フォント・文字サイズ・行間は**明示指定されたものだけ**。指定のない文字はレイアウト / マスター / テーマの値を継承している。\n\n")

    w("## 見出し一覧\n\n")
    for s in slides:
        w("- p.%d%s %s\n" % (s.number, "（非表示）" if s.hidden else "", s.title or "（タイトルなし）"))
    w("\n")

    for s in slides:
        w("## p.%d%s %s\n\n" % (s.number, "（非表示）" if s.hidden else "", s.title or "（タイトルなし）"))
        meta = []
        if s.layout:
            meta.append("レイアウト: %s" % s.layout)
        if s.pictures:
            meta.append("画像 %d" % s.pictures)
        if s.charts:
            meta.append("グラフ %d" % s.charts)
        if s.diagrams:
            meta.append("SmartArt %d" % s.diagrams)
        if s.has_math:
            meta.append("数式あり")
        if s.animations:
            meta.append("アニメーション %d" % s.animations)
        if s.transition:
            meta.append("画面切り替え効果あり")
        if meta:
            w("- " + " / ".join(meta) + "\n")
        if s.fonts:
            w("- フォント指定: %s\n" % fmt_set(s.fonts))
        if s.sizes:
            w("- 文字サイズ指定: %s\n" % fmt_set(s.sizes, "pt"))
        if s.line_spacings:
            w("- 行間指定: %s\n" % fmt_set(s.line_spacings))
        if meta or s.fonts or s.sizes or s.line_spacings:
            w("\n")

        for kind, data in s.blocks:
            if kind == "text":
                for lvl, text in data:
                    lines = text.split("\n")
                    w("%s- %s\n" % ("  " * lvl, lines[0]))
                    for extra in lines[1:]:
                        w("%s  %s\n" % ("  " * lvl, extra))
                w("\n")
            elif kind == "table" and data:
                width = max(len(r) for r in data)
                rows = [r + [""] * (width - len(r)) for r in data]
                w("| " + " | ".join(rows[0]) + " |\n")
                w("|" + "---|" * width + "\n")
                for r in rows[1:]:
                    w("| " + " | ".join(r) + " |\n")
                w("\n")
        if s.notes:
            w("**ノート:**\n\n")
            for line in s.notes:
                w("> %s\n" % line.replace("\n", " "))
            w("\n")

    w("## レンダリング\n\n")
    for line in render_lines:
        w("- %s\n" % line)


def main(argv=None):
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("file", type=Path)
    ap.add_argument("--outdir", type=Path,
                    help="PDF / PNG の出力先。この中に実行ごとの新しいフォルダを作る（既定: 一時ディレクトリ）")
    ap.add_argument("--no-render", action="store_true", help="PDF / PNG を作らない")
    ap.add_argument("--include-hidden", action="store_true",
                    help="非表示スライドも PDF / PNG に含める（既定: 含めない）")
    args = ap.parse_args(argv)

    src = args.file.expanduser().resolve()
    if not src.is_file():
        print("ファイルがない: %s" % src, file=sys.stderr)
        return 2
    ext = src.suffix.lower()
    if ext not in OOXML_EXT | CONVERTIBLE_EXT:
        print("対応していない形式: %s" % ext, file=sys.stderr)
        return 2

    soffice = find_soffice()
    # 出力先は LibreOffice で何かを書き出すときにだけ作る。--outdir を指定されても、
    # その中に毎回新しいフォルダを作って書き出す。同名の既存ファイルを上書きしたり、
    # 前回の出力を今回の結果と取り違えたりしないため
    needs_outdir = soffice is not None and (ext in CONVERTIBLE_EXT or not args.no_render)
    outdir = None
    if needs_outdir:
        base = None
        if args.outdir:
            base = args.outdir.expanduser().resolve()
            base.mkdir(parents=True, exist_ok=True)
        stamp = time.strftime("%Y%m%d-%H%M%S")
        outdir = Path(tempfile.mkdtemp(prefix="slide-review-%s-%s-" % (src.stem, stamp),
                                       dir=str(base) if base else None))

    readable = src
    if ext in CONVERTIBLE_EXT:
        if not soffice:
            print("%s を読むには LibreOffice が必要。PowerPoint で .pptx か PDF に"
                  "書き出して渡してほしい" % ext, file=sys.stderr)
            return 3
        try:
            readable = soffice_convert(soffice, src, "pptx", outdir)
        except (RuntimeError, OSError) as e:
            print("%s を .pptx に変換できなかった: %s" % (ext, e), file=sys.stderr)
            shutil.rmtree(str(outdir), ignore_errors=True)  # この実行で作ったフォルダだけ
            return 2

    try:
        slides, size_text, fonts = read_presentation(readable)
    except (zipfile.BadZipFile, ValueError, ET.ParseError) as e:
        print("読み取れなかった: %s" % e, file=sys.stderr)
        if outdir:
            shutil.rmtree(str(outdir), ignore_errors=True)  # この実行で作ったフォルダだけ
        return 2

    render_lines = []
    pdf = None
    if args.no_render:
        render_lines.append("未実施（--no-render）")
    elif not soffice:
        render_lines.append("未実施: LibreOffice が見つからない。見た目を確認するには、"
                            "PowerPoint で PDF に書き出したものを別途受け取る")
    else:
        try:
            pdf = soffice_convert(soffice, readable, "pdf", outdir,
                                  EXPORT_HIDDEN if args.include_hidden else None)
        except (RuntimeError, OSError) as e:
            render_lines.append("失敗: %s" % e)
        if pdf:
            render_lines.append("PDF: %s" % pdf)
            try:
                png_dir = render_pngs(pdf, outdir)
                if png_dir:
                    render_lines.append("PNG: %s（page-*.png、PDF のページ順）" % png_dir)
            except subprocess.CalledProcessError as e:
                # PDF はできているので、描画の失敗としては扱わない
                render_lines.append("PNG は作れなかった（PDF は使える）: pdftoppm が終了コード %d で失敗"
                                    % e.returncode)
            except (subprocess.SubprocessError, OSError) as e:
                render_lines.append("PNG は作れなかった（PDF は使える）: %s" % e)
            mapping = page_map_line(slides, args.include_hidden, count_pdf_pages(pdf))
            if mapping:
                render_lines.append(mapping)
            render_lines.append("LibreOffice での描画。指定フォントがこの環境にない場合は代替フォントで"
                                "描かれ、改行位置やはみ出しが PowerPoint と異なることがある")

    if outdir and pdf is None:
        # 描画結果がないなら出力フォルダは要らない。.ppt から変換した .pptx（資料の複製）も残さない
        shutil.rmtree(str(outdir), ignore_errors=True)

    report(src, slides, size_text, fonts, render_lines)
    return 0


if __name__ == "__main__":
    sys.exit(main())
