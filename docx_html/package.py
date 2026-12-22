"""Reading and writing the DOCX zip package, and following relationships."""
import os
import posixpath
import shutil
import subprocess
import tempfile
import zipfile

from lxml import etree


def read_docx(path):
    """Return {part name: bytes} in the archive's order."""
    parts = {}
    with zipfile.ZipFile(path) as z:
        for info in z.infolist():
            if not info.is_dir():
                parts[info.filename] = z.read(info)
    return parts


def write_docx(parts, path):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)


def rels_for(parts, part):
    """[(id, type, target part name)] for a part ("" for the package)."""
    folder, base = posixpath.split(part)
    rels_name = posixpath.join(folder, "_rels", base + ".rels")
    out = []
    if rels_name in parts:
        for rel in etree.fromstring(parts[rels_name]):
            if not isinstance(rel.tag, str) or rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            if target.startswith("/"):
                name = target.lstrip("/")
            else:
                name = posixpath.normpath(posixpath.join(folder, target))
            out.append((rel.get("Id"), rel.get("Type", ""), name))
    return out


def find_rel(parts, part, suffix):
    for _id, rel_type, name in rels_for(parts, part):
        if rel_type.endswith(suffix) and name in parts:
            return name
    return None


def main_part(parts):
    return find_rel(parts, "", "/officeDocument") or "word/document.xml"


def load(path):
    """read_docx, converting legacy formats (.doc, .rtf, .odt, .wpd ...) first.

    The conversion to .docx is done by LibreOffice if installed, else by macOS
    textutil (.doc/.rtf/.odt only). That first step is NOT lossless; everything
    after it is.
    """
    if zipfile.is_zipfile(path) and os.path.splitext(path)[1].lower() in (".docx", ".docm", ".dotx"):
        return read_docx(path)
    with tempfile.TemporaryDirectory() as folder:
        office = shutil.which("soffice") or shutil.which("libreoffice")
        out = os.path.join(folder, os.path.splitext(os.path.basename(path))[0] + ".docx")
        if office:
            subprocess.run([office, "--headless", "--convert-to", "docx", "--outdir", folder, path],
                           check=True, capture_output=True)
        elif shutil.which("textutil"):
            subprocess.run(["textutil", "-convert", "docx", "-output", out, path], check=True)
        else:
            raise RuntimeError("need LibreOffice (soffice) to read %s" % path)
        return read_docx(out)
