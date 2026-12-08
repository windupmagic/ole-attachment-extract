#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""extract_ole_attachments.py — 提取 Office (pptx/docx/xlsx) 内嵌附件并尽量还原真实文件名。

命名优先级:
  1. OLE 流 \x01Ole10Native 的 label 字段（PowerShell 里称为 8.3，实为插入时记录的原文件名）
  2. 图标预览 WMF/EMF 中的文本记录（showAsIcon 图标下方的显示名称）
  3. Part编号_CompObj类型名.ProgID推断后缀

用法: python extract_ole_attachments.py <office文件> [-o 输出目录] [--dry-run]
依赖: olefile (pip install olefile), Windows 中文环境建议 GBK 解码（已内置）。
"""
import argparse
import io
import os
import posixpath
import re
import struct
import sys
import zipfile

try:
    import olefile
except ImportError:
    sys.exit("missing dependency: run  pip install olefile")

CJK = re.compile(r"[\u4e00-\u9fff]")
EXT_RE = re.compile(r"\.(xlsx|xls|xlsm|docx|doc|pptx|ppt|pdf|zip|txt|csv|rtf|vsd|msg)\b", re.I)
FONT_RE = re.compile(r"(YaHei|SimSun|SimHei|MS Gothic|Segoe|Arial|Tahoma|Gothic)")
PROGID_EXT = [
    ("excel.sheet.12", ".xlsx"), ("excelml", ".xlsx"), ("excel.sheet", ".xls"),
    ("acroexch", ".pdf"), ("pdf", ".pdf"),
    ("word.document.12", ".docx"), ("word.document", ".doc"),
    ("powerpoint", ".ppt"), ("visio", ".vsd"),
]
KNOWN_EXTS = {".xlsx", ".xls", ".xlsm", ".docx", ".doc", ".docm", ".pptx", ".ppt",
              ".pdf", ".zip", ".txt", ".csv", ".rtf", ".vsd", ".msg", ".bin"}


def fix_stdout():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def sanitize(s):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", s or "").strip(" .")
    return s[:120]


def read_zstr(b, off):
    """null 结尾 ANSI 串，GBK 优先（中文 Office 存的 GBK 是常态）"""
    j = b.find(b"\x00", off)
    if j < 0:
        return "", off
    raw = b[off:j]
    try:
        s = raw.decode("gbk")
        if "\ufffd" in s:
            raise UnicodeDecodeError
    except Exception:
        s = raw.decode("cp1252", "ignore")
    return s, j + 1


# ---------- CompObj (MS-COBJ) ----------

def parse_compobj(b):
    out = {"clsid": "", "type_name": "", "prog_id": "", "strings": []}
    if len(b) < 32 or b[2:4] != b"\xfe\xff":
        return out
    out["clsid"] = "<%s>" % "-".join([b[12:16].hex(), b[16:18].hex(), b[18:20].hex(),
                                      b[20:22].hex(), b[22:28].hex()]).upper()
    pos = 28
    while pos + 4 <= len(b):
        n, = struct.unpack("<I", b[pos:pos + 4])
        if n == 0:
            break
        s, _ = read_zstr(b, pos + 4)
        out["strings"].append(s)
        pos += 4 + n
    if out["strings"]:
        out["type_name"] = out["strings"][0]
    for s in out["strings"][1:]:
        if re.match(r"^[\w.]+$", s) and "." in s and len(set(s)) > 5:
            out["prog_id"] = s
            break
    # 过滤 9FBE85 填充产生的循环乱码
    out["type_name"] = sanitize(out["type_name"]) if _plausible(out["type_name"]) else ""
    return out


def _plausible(s):
    return bool(s) and not (len(s) >= 6 and len(set(s[:6])) <= 2)


def guess_ext(prog_id, data=b""):
    pid = (prog_id or "").lower()
    for k, v in PROGID_EXT:
        if k in pid:
            return v
    if data[:2] == b"PK":
        try:
            ct = zipfile.ZipFile(io.BytesIO(data)).read("[Content_Types].xml").decode("utf-8", "ignore")
            for token, e in (("spreadsheet", ".xlsx"), ("wordprocessing", ".docx"), ("presentation", ".pptx")):
                if token in ct:
                    return e
        except Exception:
            pass
        return ".zip"
    if data[:5] == b"%PDF-":
        return ".pdf"
    if data[:4] == b"\xd0\xcf\x11\xe0":
        return ".ole"
    return ".bin"


# ---------- payload 流解析 ----------

def parse_ole10native(b):
    i = 6
    label, i = read_zstr(b, i)
    path, i = read_zstr(b, i)
    u2, = struct.unpack("<I", b[i + 4:i + 8]) if len(b) >= i + 8 else (0,)
    if 0 < u2 < 2000:
        i += 8 + u2  # 跳过 temp path 长度域+串
    flen, = struct.unpack("<I", b[i:i + 4]) if len(b) >= i + 4 else (0,)
    if flen and i + 4 + flen <= len(b):
        return label, path, b[i + 4:i + 4 + flen]
    for pat in (b"%PDF", b"PK\x03\x04", b"\xd0\xcf\x11\xe0"):
        p = b.find(pat, i)
        if p >= 0:
            return label, path, b[p:]
    return label, path, b[i:]


def parse_packager(b):
    """Packager 格式头部解析；裸 zip/OLE 则返回 None。"""
    if b[:2] != b"\x01\x00" or len(b) < 20:
        return None
    label, i = read_zstr(b, 2)
    path, i = read_zstr(b, i)
    if not _plausible(label) and "." not in label:
        label = ""
    m = re.search(rb"(%PDF|\x50\x4b\x03\x04|\xd0\xcf\x11\xe0)", b[i:], re.S)
    if m and m.start() < min(800, len(b) - i):
        return label or path.split("\\")[-1] or path.split("/")[-1] or "", b[i + m.start():]
    return None


# ---------- 图标预览 caption ----------

def wmf_text_candidates(b):
    start = 18
    if b[:4] == b"\xd7\xcd\xc6\x9a":
        start = 22
    cands = []
    for m in re.finditer(rb"[\x20-\x7e\x81-\xfe]{4,}", b[start:]):
        seg = m.group().split(b"\x00")[0]
        try:
            t = seg.decode("gbk", "ignore")
        except Exception:
            continue
        cands.append((m.start() + start, t))
    return cands


def emf_text_records(b):
    texts, pos = [], 0
    if b[:4] != b"\x01\x00\x00\x00":
        i = b.find(b"\x01\x00\x00\x00")
        if i < 0:
            return texts
        b, pos = b[i:], 0
    while pos + 8 <= len(b):
        typ, size = struct.unpack("<II", b[pos:pos + 8])
        if size < 8 or pos + size > len(b):
            break
        if typ == 84:
            n, = struct.unpack("<I", b[pos + 44:pos + 48])
            if 0 < n < 300:
                texts.append(b[pos + 76:pos + 76 + n * 2].decode("utf-16-le", "ignore"))
        pos += (size + 3) & ~3
    return texts


def assemble_caption(lines):
    keep, seen = [], set()
    for t in lines:
        t = t.replace("\u0000", "").strip().lstrip("\\")
        t = re.sub(r"(?<=[\u4e00-\u9fff])[WQ]\s*$", "", t).strip()
        if not t or len(t) > 30 or t in seen:
            continue
        if not (CJK.search(t) or EXT_RE.search(t)) or FONT_RE.search(t) or not _plausible(t):
            continue
        seen.add(t)
        keep.append(t)
    if not keep or len(keep) > 4:
        return ""  # 太多文本 = 数据大表截图而非图标，弃用
    name = "".join(keep)
    return name if EXT_RE.search(name) or CJK.search(name) else ""


def caption_from_preview(pv, fname):
    low = fname.lower()
    if low.endswith(".wmf"):
        cands = wmf_text_candidates(pv)
        font_pos = max((p for p, t in cands if FONT_RE.search(t)), default=-1)
        lines = [t for p, t in cands if p >= font_pos]
        return assemble_caption(lines)
    if low.endswith(".emf"):
        return assemble_caption(emf_text_records(pv))
    return ""


# ---------- 定位 part / 图标 ----------

def part_target(base, target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(base), target))


def find_refs(z):
    """emb文件名 -> (part, oleObj显示名, 图标预览media路径)"""
    refs = {}
    for n in z.namelist():
        if not (n.endswith(".rels") and ("/slides/" in n or "/word/" in n)):
            continue
        try:
            data = z.read(n).decode("utf-8", "ignore")
        except KeyError:
            continue
        rel_all = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', data))
        part = n.replace("_rels/", "").replace(".rels", "")
        try:
            xml = z.read(part).decode("utf-8", "ignore")
        except KeyError:
            continue
        if "/slides/" in n:
            pat = r'<p:oleObj[^>]*r:(?:id|embed)="(rId\d+)"'
        elif "/word/" in n:
            pat = r'<o:OLEObject[^>]*r:id="(rId\d+)"'
        else:
            continue
        for m in re.finditer(pat, xml):
            rid = m.group(1)
            tgt = rel_all.get(rid, "")
            if "embeddings" not in tgt and not tgt.lower().endswith((".xlsx", ".xls", ".docm", ".docx", ".bin")):
                continue
            emb = posixpath.basename(tgt)
            pos = m.start()
            if "/slides/" in part:
                o = xml.rfind("<p:graphicFrame>", 0, pos)
                c = xml.find("</p:graphicFrame>", pos)
                gseg = xml[o:c] if o >= 0 and c > 0 else xml[pos:pos + 3000]
            elif "/word/" in part:
                o = xml.rfind("<w:object", 0, pos)
                c = xml.find("/w:object>", pos)
                gseg = xml[o:c] if o >= 0 and c > 0 else ""
            else:
                gseg = ""
            nm = re.search(r'<p:oleObj[^>]*name="([^"]*)"', gseg)
            prev = None
            fseg = gseg[gseg.find("<mc:Fallback>"):] if "<mc:Fallback>" in gseg else gseg
            if not fseg:
                fseg = gseg
            for br in re.findall(r'<a:blip r:embed="(rId\d+)"', fseg):
                t2 = rel_all.get(br, "")
                if "/media/" in t2:
                    prev = part_target(part, t2)
                    break
            if prev is None:
                for br in re.findall(r'<v:imagedata o:relid="(rId\d+)"', gseg):
                    t2 = rel_all.get(br, "")
                    if "/media/" in t2:
                        prev = part_target(part, t2)
                        break
            refs[emb] = (part, nm.group(1) if nm else "", prev)
    return refs


# ---------- 主流程 ----------

def main():
    fix_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("office_file")
    ap.add_argument("-o", "--outdir")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    z = zipfile.ZipFile(a.office_file)
    embs = {posixpath.basename(n): n for n in z.namelist()
            if "/embeddings/" in n and not n.endswith("/")}
    if not embs:
        print("未发现任何内嵌附件 (*/embeddings/*)")
        return
    out = a.outdir or os.path.splitext(a.office_file)[0] + "_附件"
    os.makedirs(out, exist_ok=True)
    refs = find_refs(z)
    report, used = [], {}

    for emb in sorted(embs):
        raw = z.read(embs[emb])
        part, oname, prev = refs.get(emb, ("<orphan>", "", None))
        m = re.search(r"(\d+)", part)
        tag = "%s%s" % (posixpath.basename(part).split(".")[0], "_" + m.group(1) if m else "")

        name, data, src = None, None, ""
        comp = {"type_name": oname, "prog_id": ""}
        if raw[:4] == b"\xd0\xcf\x11\xe0":
            ole = olefile.OleFileIO(raw)
            if ole.exists("\x01CompObj"):
                comp2 = parse_compobj(ole.openstream("\x01CompObj").read())
                comp.update({k: v for k, v in comp2.items() if v})
            if ole.exists("\x01Ole10Native"):
                name, _, data = parse_ole10native(ole.openstream("\x01Ole10Native").read())
                src = "Ole10Native"
            elif ole.exists("CONTENTS"):
                data = ole.openstream("CONTENTS").read()
                src = "CONTENTS"
            elif ole.exists("Package"):
                pbf = ole.openstream("Package").read()
                pk = parse_packager(pbf)
                if pk:
                    name, data = pk
                    src = "Package(packager)"
                else:
                    data, src = pbf, "Package(raw)"
            elif ole.exists("Workbook") or ole.exists("Book"):
                data = ole.openstream("Workbook" if ole.exists("Workbook") else "Book").read()
                src = "Workbook"
            elif ole.exists("WordDocument"):
                data = ole.openstream("WordDocument").read()
                src = "WordDocument"
            ole.close()
            ext = guess_ext(comp["prog_id"], data or b"")
        else:
            data, src, ext = raw, "direct", guess_ext("", raw)
            comp = {"type_name": "", "prog_id": ""}

        data = data or b""
        if not (name and _plausible(name) and (CJK.search(name) or re.search(r"[\w]", name))) and prev:
            cap = caption_from_preview(z.read(prev), prev)
            if cap:
                name, src = cap, src + "+iconCaption"

        base = sanitize(name or "")
        if base:
            have, e2 = posixpath.splitext(base)
            if e2.lower() in KNOWN_EXTS and have:
                fname = base
            else:
                fname = base + (ext if ext != ".bin" else (e2 or ".bin"))
        else:
            fbtype = comp.get("type_name") or comp.get("prog_id") or oname or "附件"
            fname = "%s_%s%s" % (tag, sanitize(fbtype), ext if ext != ".bin" else "")
        if os.path.splitext(fname)[1].lower() not in KNOWN_EXTS and ext:
            fname += ext

        stemx, e3 = posixpath.splitext(fname)
        cnt = 1
        while fname.lower() in used:
            cnt += 1
            fname = "%s_%d%s" % (stemx, cnt, e3)
        used[fname.lower()] = emb
        if not a.dry_run:
            open(os.path.join(out, fname), "wb").write(data)
        report.append("%s [%s] part=%s objName=%r -> %s  (%d bytes, ProgID=%s)"
                      % (emb, src, part, oname, fname, len(data), comp.get("prog_id", "")))

    print("\n".join(report))
    if not a.dry_run:
        open(os.path.join(out, "_提取报告.txt"), "w", encoding="utf-8").write("\n".join(report) + "\n")
        print("\noutdir:", out)


if __name__ == "__main__":
    main()
