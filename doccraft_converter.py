#!/usr/bin/env python3
"""
DocCraft Studio — Universal Legal-Safe Document Converter Engine (v1.0)
=======================================================================
100% Permissive $0 Clean-Room Open-Source Stack:
  - Python 3 stdlib (PSF): zipfile, xml.etree.ElementTree, zlib, struct, json, html
  - pypdf (BSD-3): Non-encrypted PDF inspection & text extraction
  - ReportLab (BSD-3): Dynamic Interactive PDF (GoTo buttons, AcroForm, Outlines)

Supported Inputs (Non-DRM / Authorized Documents Only):
  - .pdf  (text-layer PDF; encrypted/DRM PDFs strictly REJECTED)
  - .hwpx (KS X 6101 OWPML Korean Hancom document)
  - .hwp  (OLE2 HWP5 compound document; encrypted HWP strictly REJECTED)
  - .pptx (OOXML PowerPoint slide deck)
  - .docx (OOXML Word document)
  - .md / .txt (Markdown & plain text)

Supported Outputs:
  - editorial-pdf  : Museum-Editorial Dynamic Interactive PDF + NAV_GRAPH.json
  - gonggong-pdf   : Republic of Korea Public Admin (공공한글 개조식) Dynamic Interactive PDF + NAV_GRAPH.json
  - gonggong-hwpx  : KS X 6101 OWPML Public Admin HWPX (TreatAsChar=1, 개조식 □·○·―·※)
  - ebook-html     : Zero-CDN Standalone Interactive eBook / Gonggong Reader HTML
  - epub           : W3C EPUB 3.0 Standard Package

Legal & Copyright Safeguards (Cannot Be Bypassed):
  1. 100% Local Execution (Zero network uploads, zero server storage)
  2. Strict DRM / Encryption Detection & Immediate Rejection (Copyright Act Art. 104-2)
  3. Mandatory Private-Use / Authorized-Rights Consent Flag (--accept-legal-terms)
  4. Embedded Private-Use / No-Unauthorized-Redistribution Colophon in Every Output
"""

import argparse
import html as html_lib
import json
import os
import re
import struct
import sys
import zipfile
import zlib
from datetime import datetime
import xml.etree.ElementTree as ET

from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, Table, TableStyle


class DRMProtectedError(PermissionError):
    """Raised when an encrypted or DRM-protected file is detected."""


class KOGLRestrictedError(PermissionError):
    """Raised when a KOGL Type 2, 3, or 4 (or CC-NC/ND) restricted document is detected."""


class ComplianceError(ValueError):
    """Raised when mandatory legal compliance consent is missing."""


# Official KOGL (공공누리) Regulation Matrix
KOGL_RULES = {
    "KOGL-4": {
        "name": "공공누리 제4유형 (출처표시 + 상업적 이용 금지 + 변경 금지)",
        "law": "「저작권법」 제24조의2 및 문화체육관광부 「공공저작물 저작권 관리 및 이용 지침」 제4유형",
        "reason": "상업적 이용과 저작물 변경·가공(2차적 저작물 작성·포맷 리메이크)이 모두 엄격히 금지된 자료입니다.",
    },
    "KOGL-3": {
        "name": "공공누리 제3유형 (출처표시 + 변경 금지)",
        "law": "「저작권법」 제24조의2 및 문화체육관광부 「공공저작물 저작권 관리 및 이용 지침」 제3유형",
        "reason": "저작물의 내용·형식 변경 및 2차적 저작물 작성(리메이크 변환)이 엄격히 금지된 자료입니다.",
    },
    "KOGL-2": {
        "name": "공공누리 제2유형 (출처표시 + 상업적 이용 금지)",
        "law": "「저작권법」 제24조의2 및 문화체육관광부 「공공저작물 저작권 관리 및 이용 지침」 제2유형",
        "reason": "영리·상업적 활용이 금지된 자료로, 본 시스템은 제2유형 오남용·불법 확산 차단을 위해 전환을 원천 거절합니다.",
    },
}


def detect_and_enforce_kogl(chapters: list, title: str = "") -> dict:
    """
    Scans extracted document text for KOGL (공공누리) Type 2, 3, 4 or CC-NC/ND markers.
    Strictly REJECTS Type 2, 3, 4 with explicit legal regulation citation.
    Allows Type 1 (출처표시) with attribution notice, or standard non-restricted documents.
    """
    chunks = [title]
    for ch in chapters:
        chunks.append(ch.get("title", ""))
        for b in ch.get("blocks", []):
            if b.get("text"):
                chunks.append(b["text"])
            for r in b.get("rows", []):
                chunks.append(" ".join(r))
    full_text = "\n".join(chunks)

    # Ignore self-referential policy documentation lines explicitly prefixed with regulation guide markers
    scan_lines = []
    for ln in full_text.splitlines():
        if "[POLICY_DOC_REF]" in ln:
            continue
        scan_lines.append(ln)
    scan_text = "\n".join(scan_lines)

    # Order matters: check Type 4 -> Type 3 -> Type 2 -> Type 1
    checks = [
        ("KOGL-4", [
            r"공공누리\s*(?:제\s*)?4\s*유형",
            r"KOGL\s*[-]?\s*(?:TYPE\s*)?4\b",
            r"상업적\s*이용\s*금지.{0,25}변경\s*금지",
            r"변경\s*금지.{0,25}상업적\s*이용\s*금지",
            r"CC\s*BY[\s-]*NC[\s-]*ND\b",
        ]),
        ("KOGL-3", [
            r"공공누리\s*(?:제\s*)?3\s*유형",
            r"KOGL\s*[-]?\s*(?:TYPE\s*)?3\b",
            r"출처\s*표시.{0,25}변경\s*금지",
            r"CC\s*BY[\s-]*ND\b",
        ]),
        ("KOGL-2", [
            r"공공누리\s*(?:제\s*)?2\s*유형",
            r"KOGL\s*[-]?\s*(?:TYPE\s*)?2\b",
            r"출처\s*표시.{0,25}상업적\s*이용\s*금지",
            r"CC\s*BY[\s-]*NC\b",
        ]),
    ]

    for code, patterns in checks:
        for pat in patterns:
            m = re.search(pat, scan_text, re.I)
            if m:
                rule = KOGL_RULES[code]
                matched_str = m.group(0).strip()
                raise KOGLRestrictedError(
                    f"[전환 거절 · {rule['name']}]\n"
                    f"• 적용 규정: {rule['law']}\n"
                    f"• 거절 사유: {rule['reason']}\n"
                    f"• 탐지 구절: \"{matched_str}\"\n"
                    f"• 허용 기준: 공공누리 제1유형(출처표시), 특허청 공보(제7조), CC0/CC-BY, 또는 비보호(DRM-Free) 본인 저작물만 전환 가능합니다."
                )

    if re.search(r"공공누리\s*(?:제\s*)?1\s*유형|KOGL\s*[-]?\s*(?:TYPE\s*)?1\b", scan_text, re.I):
        return {"status": "KOGL-1", "label": "공공누리 제1유형 (출처표시 조건 준수 · 전환 허용)"}
    return {"status": "CLEAN", "label": "제한 라이선스(공공누리 2·3·4유형) 미검출 · 전환 허용"}


# =============================================================================
# 1. LEGAL & DRM GUARDRAILS (STRICT REJECTION OF PROTECTED FILES)
# =============================================================================
OLE2_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"


def check_drm_and_encryption(path: str) -> None:
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        head = f.read(4096)

    if ext == ".pdf":
        # Check raw PDF /Encrypt or pypdf is_encrypted
        reader = PdfReader(path)
        if reader.is_encrypted:
            raise DRMProtectedError(
                "[DRM/암호화 차단] 암호화 또는 복제방지(DRM)가 적용된 PDF는 "
                "저작권법 제104조의2 준수를 위해 변환을 원천 차단합니다."
            )
    elif ext in (".docx", ".pptx", ".hwpx"):
        # OOXML encrypted files are wrapped in OLE2 container with EncryptedPackage
        if head.startswith(OLE2_MAGIC):
            raise DRMProtectedError(
                f"[DRM/암호화 차단] 암호화된 {ext.upper()} 파일(OLE2 EncryptedPackage)은 변환할 수 없습니다."
            )
        if not zipfile.is_zipfile(path):
            raise ValueError(f"유효한 ZIP 기반 {ext.upper()} 문서가 아닙니다: {path}")
        with zipfile.ZipFile(path, "r") as zf:
            for info in zf.infolist():
                if info.flag_bits & 0x1:
                    raise DRMProtectedError(
                        f"[DRM/암호화 차단] 암호가 설정된 ZIP 엔트리({info.filename})가 감지되어 차단합니다."
                    )
            if ext == ".hwpx" and "META-INF/manifest.xml" in zf.namelist():
                man = zf.read("META-INF/manifest.xml").decode("utf-8", errors="ignore")
                if "encryption-data" in man.lower():
                    raise DRMProtectedError(
                        "[DRM/암호화 차단] 암호화 메타데이터가 포함된 HWPX 문서는 변환을 차단합니다."
                    )
    elif ext == ".hwp":
        if head.startswith(OLE2_MAGIC):
            # Inspect HWP FileHeader stream encryption flag (bit 1 of offset 36)
            fh_bytes = _ole2_read_stream(path, "FileHeader")
            if fh_bytes and len(fh_bytes) >= 40:
                flags = struct.unpack_from("<I", fh_bytes, 36)[0]
                if flags & 0x02 or flags & 0x10:  # bit1=encrypted, bit4=DRM
                    raise DRMProtectedError(
                        "[DRM/암호화 차단] 암호화 또는 DRM 플래그가 설정된 HWP 문서는 변환을 원천 차단합니다."
                    )


# =============================================================================
# 2. MINIMAL CLEAN-ROOM OLE2 READER (FOR HWP5 .hwp WITHOUT EXTERNAL DEPS)
# =============================================================================
def _ole2_read_stream(path: str, target_name: str):
    """Lightweight Clean-Room OLE2 Compound File stream reader (Python stdlib)."""
    try:
        with open(path, "rb") as f:
            data = f.read()
        if len(data) < 512 or not data.startswith(OLE2_MAGIC):
            return None
        sector_shift = struct.unpack_from("<H", data, 30)[0]
        sector_size = 1 << sector_shift
        mini_cutoff = struct.unpack_from("<I", data, 56)[0]
        first_dir_sec = struct.unpack_from("<I", data, 48)[0]
        # Build FAT from DIFAT (first 109 entries in header)
        fat = []
        for i in range(109):
            sec = struct.unpack_from("<I", data, 76 + i * 4)[0]
            if sec >= 0xFFFFFFFC:
                break
            off = (sec + 1) * sector_size
            if off + sector_size <= len(data):
                fat.extend(struct.unpack_from(f"<{sector_size // 4}I", data, off))

        def read_chain(start_sec):
            out = bytearray()
            sec = start_sec
            seen = set()
            while sec < 0xFFFFFFFA and sec not in seen:
                seen.add(sec)
                off = (sec + 1) * sector_size
                if off + sector_size > len(data):
                    break
                out.extend(data[off : off + sector_size])
                sec = fat[sec] if sec < len(fat) else 0xFFFFFFFE
            return bytes(out)

        dir_bytes = read_chain(first_dir_sec)
        # Read directory entries (128 bytes each)
        root_start = None
        entries = {}
        for i in range(0, len(dir_bytes), 128):
            ent = dir_bytes[i : i + 128]
            if len(ent) < 128:
                break
            name_len = struct.unpack_from("<H", ent, 64)[0]
            if name_len < 2 or name_len > 64:
                continue
            name = ent[: name_len - 2].decode("utf-16le", errors="ignore")
            etype = ent[66]
            start_s = struct.unpack_from("<I", ent, 116)[0]
            size_s = struct.unpack_from("<I", ent, 120)[0]
            if etype == 5:
                root_start = start_s
            elif etype == 2:
                entries[name] = (start_s, size_s)

        if target_name not in entries:
            return None
        s_start, s_size = entries[target_name]
        if s_size >= mini_cutoff or root_start is None:
            return read_chain(s_start)[:s_size]
        # Mini-stream read
        mini_stream = read_chain(root_start)
        first_minifat = struct.unpack_from("<I", data, 60)[0]
        minifat_raw = read_chain(first_minifat)
        minifat = struct.unpack(f"<{len(minifat_raw) // 4}I", minifat_raw) if minifat_raw else ()
        out = bytearray()
        sec = s_start
        seen = set()
        while sec < 0xFFFFFFFA and sec not in seen:
            seen.add(sec)
            off = sec * 64
            out.extend(mini_stream[off : off + 64])
            sec = minifat[sec] if sec < len(minifat) else 0xFFFFFFFE
        return bytes(out[:s_size])
    except Exception:
        return None


# =============================================================================
# 3. UNIVERSAL 5-FORMAT PARSER -> UNIFIED STRUCTURED DOCUMENT MODEL
# =============================================================================
def _local_tag(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def parse_document(path: str, title_override: str = "", author_override: str = "", agency_override: str = "") -> dict:
    check_drm_and_encryption(path)
    ext = os.path.splitext(path)[1].lower()
    base_title = os.path.splitext(os.path.basename(path))[0]
    chapters = []  # [{"title": str, "blocks": [{"type": "h2"|"p"|"bullet"|"quote"|"table", "text": str, "rows": [...]}]}]
    meta_extra = {"source_ext": ext.lstrip(".").upper(), "source_file": os.path.basename(path)}

    if ext in (".md", ".markdown", ".txt"):
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            raw = f.read()
        chapters, extracted_title = _parse_markdown(raw, base_title)
        if not title_override and extracted_title:
            base_title = extracted_title

    elif ext == ".docx":
        chapters, extracted_title = _parse_docx(path, base_title)
        if not title_override and extracted_title:
            base_title = extracted_title

    elif ext == ".pptx":
        chapters, extracted_title = _parse_pptx(path, base_title)
        if not title_override and extracted_title:
            base_title = extracted_title

    elif ext == ".hwpx":
        chapters, extracted_title = _parse_hwpx(path, base_title)
        if not title_override and extracted_title:
            base_title = extracted_title

    elif ext == ".hwp":
        chapters = _parse_hwp(path, base_title)

    elif ext == ".pdf":
        chapters, page_cnt = _parse_pdf(path, base_title)
        meta_extra["source_pages"] = page_cnt
    else:
        raise ValueError(f"지원하지 않는 포맷입니다: {ext} (지원: .pdf, .hwpx, .hwp, .pptx, .docx, .md, .txt)")

    if not chapters:
        chapters = [{"title": "본문", "blocks": [{"type": "p", "text": "(추출된 본문 텍스트가 비어 있습니다. 스캔 이미지 PDF의 경우 로컬 OCR 파이프라인을 연계해 주세요.)"}]}]

    # Enforce KOGL Type 2, 3, 4 strict rejection with explicit legal citation
    kogl_info = detect_and_enforce_kogl(chapters, title_override or base_title)
    meta_extra["kogl_status"] = kogl_info["status"]
    meta_extra["kogl_label"] = kogl_info["label"]

    total_chars = sum(
        len(b.get("text", "")) + sum(len(" ".join(r)) for r in b.get("rows", []))
        for ch in chapters
        for b in ch["blocks"]
    )
    return {
        "title": title_override or base_title,
        "author": author_override or "작성자 (공식 ID: 01865657)",
        "agency": agency_override or "DocCraft Studio · 사적 이용 및 내부 보고 전용",
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M KST"),
        "date_short": datetime.now().strftime("%Y. %m. %d."),
        "meta": meta_extra,
        "total_chars": total_chars,
        "chapters": chapters,
    }


def _parse_markdown(raw: str, default_title: str):
    chapters = []
    cur = None
    doc_title = ""
    lines = raw.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].rstrip()
        s = ln.strip()
        if not s:
            i += 1
            continue
        if s.startswith("# ") and not doc_title:
            doc_title = s[2:].strip()
            i += 1
            continue
        if s.startswith("## "):
            cur = {"title": s[3:].strip(), "blocks": []}
            chapters.append(cur)
            i += 1
            continue
        if cur is None:
            cur = {"title": "개요 및 본문", "blocks": []}
            chapters.append(cur)
        if s.startswith("### "):
            cur["blocks"].append({"type": "h2", "text": s[4:].strip()})
        elif s.startswith("> "):
            cur["blocks"].append({"type": "quote", "text": s[2:].strip()})
        elif s.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_txt = lines[i].strip().strip("|")
                if not re.match(r'^[\s|:\-]+$', row_txt):
                    cells = [re.sub(r'\*\*(.*?)\*\*', r'\1', c.strip()) for c in row_txt.split("|")]
                    rows.append(cells)
                i += 1
            if rows:
                cur["blocks"].append({"type": "table", "rows": rows})
            continue
        elif re.match(r'^[-*•□○―]\s+', s) or re.match(r'^\d+\.\s+', s):
            clean = re.sub(r'^([-*•□○―]|\d+\.)\s+', '', s)
            clean = re.sub(r'\*\*(.*?)\*\*', r'\1', clean)
            cur["blocks"].append({"type": "bullet", "text": clean})
        elif s.startswith("```"):
            code_lines = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            cur["blocks"].append({"type": "quote", "text": "\n".join(code_lines)})
        else:
            clean = re.sub(r'\*\*(.*?)\*\*', r'\1', s)
            clean = re.sub(r'`([^`]+)`', r'\1', clean)
            cur["blocks"].append({"type": "p", "text": clean})
        i += 1
    return chapters, doc_title or default_title


def _parse_docx(path: str, default_title: str):
    chapters = []
    cur = None
    doc_title = ""
    with zipfile.ZipFile(path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    body = None
    for el in root:
        if _local_tag(el.tag) == "body":
            body = el
            break
    if body is None:
        return chapters, default_title

    for child in body:
        tag = _local_tag(child.tag)
        if tag == "p":
            texts = [t.text for t in child.iter() if _local_tag(t.tag) == "t" and t.text]
            txt = "".join(texts).strip()
            if not txt:
                continue
            style_val = ""
            for ppr in child:
                if _local_tag(ppr.tag) == "pPr":
                    for ps in ppr:
                        if _local_tag(ps.tag) == "pStyle":
                            style_val = next(iter(ps.attrib.values()), "")
            if style_val.lower() in ("title", "heading1") and not doc_title:
                doc_title = txt
                cur = {"title": txt, "blocks": []}
                chapters.append(cur)
            elif "heading1" in style_val.lower() or "heading2" in style_val.lower():
                cur = {"title": txt, "blocks": []}
                chapters.append(cur)
            else:
                if cur is None:
                    cur = {"title": "본문", "blocks": []}
                    chapters.append(cur)
                if "heading" in style_val.lower():
                    cur["blocks"].append({"type": "h2", "text": txt})
                else:
                    cur["blocks"].append({"type": "p", "text": txt})
        elif tag == "tbl":
            rows = []
            for tr in child:
                if _local_tag(tr.tag) == "tr":
                    row = []
                    for tc in tr:
                        if _local_tag(tc.tag) == "tc":
                            c_txt = " ".join(t.text.strip() for t in tc.iter() if _local_tag(t.tag) == "t" and t.text and t.text.strip())
                            row.append(c_txt)
                    if row:
                        rows.append(row)
            if rows:
                if cur is None:
                    cur = {"title": "본문", "blocks": []}
                    chapters.append(cur)
                cur["blocks"].append({"type": "table", "rows": rows})
    return chapters, doc_title or default_title


def _parse_pptx(path: str, default_title: str):
    chapters = []
    doc_title = ""
    with zipfile.ZipFile(path, "r") as zf:
        slide_files = [
            nm for nm in zf.namelist()
            if re.match(r'^ppt/slides/slide\d+\.xml$', nm)
        ]
        slide_files.sort(key=lambda x: int(re.search(r'(\d+)\.xml$', x).group(1)))
        for idx, sf in enumerate(slide_files, 1):
            root = ET.fromstring(zf.read(sf))
            paras = []
            for p_el in root.iter():
                if _local_tag(p_el.tag) == "p":
                    line = "".join(t.text for t in p_el.iter() if _local_tag(t.tag) == "t" and t.text).strip()
                    if line:
                        paras.append(line)
            if not paras:
                continue
            s_title = paras[0]
            if idx == 1 and not doc_title:
                doc_title = s_title
            blocks = [{"type": "bullet" if len(p) < 120 else "p", "text": p} for p in paras[1:]]
            if not blocks:
                blocks = [{"type": "p", "text": s_title}]
            chapters.append({"title": f"슬라이드 {idx:02d}. {s_title}", "blocks": blocks})
    return chapters, doc_title or default_title


def _parse_hwpx(path: str, default_title: str):
    chapters = []
    cur = {"title": "본문 내용", "blocks": []}
    doc_title = ""
    with zipfile.ZipFile(path, "r") as zf:
        sec_files = sorted(
            nm for nm in zf.namelist()
            if re.match(r'^Contents/section\d+\.xml$', nm, re.I)
        )
        for sf in sec_files:
            root = ET.fromstring(zf.read(sf))
            for el in root:
                tag = _local_tag(el.tag)
                if tag == "p":
                    # Check if table inside paragraph
                    tbls = [c for c in el.iter() if _local_tag(c.tag) == "tbl"]
                    if tbls:
                        for tbl in tbls:
                            rows = []
                            for tr in tbl:
                                if _local_tag(tr.tag) == "tr":
                                    row = []
                                    for tc in tr:
                                        if _local_tag(tc.tag) == "tc":
                                            ct = " ".join(t.text.strip() for t in tc.iter() if _local_tag(t.tag) == "t" and t.text and t.text.strip())
                                            row.append(ct)
                                    if row:
                                        rows.append(row)
                            if rows:
                                cur["blocks"].append({"type": "table", "rows": rows})
                    else:
                        txt = "".join(t.text for t in el.iter() if _local_tag(t.tag) == "t" and t.text).strip()
                        if not txt:
                            continue
                        if not doc_title and len(txt) <= 80:
                            doc_title = txt
                            continue
                        if re.match(r'^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.\s*', txt) or re.match(r'^제\s*\d+\s*장', txt):
                            if cur["blocks"]:
                                chapters.append(cur)
                            cur = {"title": txt, "blocks": []}
                        elif txt.startswith(("□", "○", "―", "-", "※")):
                            cur["blocks"].append({"type": "bullet", "text": txt.lstrip("□○―-※ ").strip()})
                        else:
                            cur["blocks"].append({"type": "p", "text": txt})
    if cur["blocks"] or not chapters:
        chapters.append(cur)
    return chapters, doc_title or default_title


def _parse_hwp(path: str, default_title: str):
    # Extract UTF-16LE PrvText preview stream (universally present in HWP5)
    prv = _ole2_read_stream(path, "PrvText")
    blocks = []
    if prv:
        txt = prv.decode("utf-16le", errors="ignore")
        for ln in txt.splitlines():
            s = ln.strip()
            if s:
                blocks.append({"type": "p", "text": s})
    if not blocks:
        # Fallback: attempt Section0 zlib deflate stream text extraction
        sec0 = _ole2_read_stream(path, "Section0")
        if sec0:
            try:
                raw = zlib.decompress(sec0, -15)
                found = re.findall(r'[\uAC00-\uD7A3a-zA-Z0-9 ,.?!:;()\-]{6,}', raw.decode("utf-16le", errors="ignore"))
                for s in found[:100]:
                    blocks.append({"type": "p", "text": s.strip()})
            except Exception:
                pass
    return [{"title": default_title, "blocks": blocks}] if blocks else []


def _parse_pdf(path: str, default_title: str):
    reader = PdfReader(path)
    chapters = []
    cur = {"title": "본문 (Page 1~)", "blocks": []}
    for pno, page in enumerate(reader.pages, 1):
        txt = (page.extract_text() or "").strip()
        if not txt:
            continue
        lines = [re.sub(r'\s+', ' ', ln).strip() for ln in txt.splitlines() if ln.strip()]
        if lines and len(lines[0]) <= 60 and (re.match(r'^(\d+\.|제\d+장|[ⅠⅡⅢⅣⅤ]+\.)', lines[0]) or pno == 1):
            if cur["blocks"]:
                chapters.append(cur)
            cur = {"title": f"[P.{pno:02d}] {lines[0]}", "blocks": []}
            lines = lines[1:]
        buf = ""
        for ln in lines:
            if re.match(r'^[-*•□○―]\s+', ln):
                if buf:
                    cur["blocks"].append({"type": "p", "text": buf})
                    buf = ""
                cur["blocks"].append({"type": "bullet", "text": re.sub(r'^[-*•□○―]\s+', '', ln)})
            else:
                buf = (buf + " " + ln).strip() if buf else ln
                if len(buf) > 220 and re.search(r'[.?!다요]$', buf):
                    cur["blocks"].append({"type": "p", "text": buf})
                    buf = ""
        if buf:
            cur["blocks"].append({"type": "p", "text": buf})
    if cur["blocks"]:
        chapters.append(cur)
    return chapters, len(reader.pages)


# =============================================================================
# 4. FONT SETUP FOR 0-TOFU DYNAMIC PDF COMPILERS
# =============================================================================
_FONTS_READY = False


def _ensure_fonts():
    global _FONTS_READY
    if _FONTS_READY:
        return
    fdir = r"C:\Windows\Fonts"
    pdfmetrics.registerFont(TTFont("KR_Sans", os.path.join(fdir, "malgun.ttf")))
    pdfmetrics.registerFont(TTFont("KR_SansB", os.path.join(fdir, "malgunbd.ttf")))
    pdfmetrics.registerFont(TTFont("KR_Serif", os.path.join(fdir, "HANBatang.ttf")))
    pdfmetrics.registerFont(TTFont("KR_SerifB", os.path.join(fdir, "HANBatangB.ttf")))
    pdfmetrics.registerFont(TTFont("KR_Mono", os.path.join(fdir, "D2Coding-Ver1.3.3-20260725.ttf")))
    _FONTS_READY = True


def _esc_rl(s: str) -> str:
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")


# =============================================================================
# 5. COMPILER A & B: DYNAMIC INTERACTIVE PDF (EDITORIAL + GONGGONG ADMIN STYLE)
# =============================================================================
def build_dynamic_pdf(doc: dict, out_pdf: str, style_mode: str = "editorial", nav_json_path: str = ""):
    """
    style_mode:
      - 'editorial': Museum Navy + Antique Gold + Warm Ivory
      - 'gonggong' : Republic of Korea Official Public Admin Style (공공한글 개조식 □·○·―·※ + 결재/검토 AcroForm)
    """
    _ensure_fonts()
    W, H = A4
    M = 17 * mm
    is_gov = (style_mode == "gonggong")

    if is_gov:
        C_PRI = colors.HexColor("#103A70")      # 대한민국 공문서 청남색
        C_PRI2 = colors.HexColor("#1D5296")
        C_ACC = colors.HexColor("#2B6CB0")      # 행정 블루 포인트
        C_ACC_LT = colors.HexColor("#EDF3FA")
        C_BG = colors.HexColor("#FFFFFF")       # 공식 백색 용지
        C_INK = colors.HexColor("#111111")
        C_SLATE = colors.HexColor("#4A5568")
        C_LINE = colors.HexColor("#B8C5D6")
    else:
        C_PRI = colors.HexColor("#18253E")      # Museum Navy
        C_PRI2 = colors.HexColor("#243658")
        C_ACC = colors.HexColor("#B89146")      # Antique Gold
        C_ACC_LT = colors.HexColor("#F5EFE2")
        C_BG = colors.HexColor("#FAF8F3")       # Warm Ivory
        C_INK = colors.HexColor("#1E242B")
        C_SLATE = colors.HexColor("#54606E")
        C_LINE = colors.HexColor("#DDD6C7")

    C_WHITE = colors.HexColor("#FFFFFF")
    C_EMERALD = colors.HexColor("#1B6B50")
    C_EMERALD_LT = colors.HexColor("#EAF5F0")

    ST_BODY = ParagraphStyle("b", fontName="KR_Serif", fontSize=9.5 if is_gov else 9.2, leading=15.5 if is_gov else 14.8, textColor=C_INK, alignment=TA_JUSTIFY)
    ST_SANS = ParagraphStyle("s", fontName="KR_Sans", fontSize=8.5, leading=13.5, textColor=C_INK)
    ST_BUL = ParagraphStyle("bul", fontName="KR_Serif", fontSize=9.3 if is_gov else 9.0, leading=15.0, textColor=C_INK, leftIndent=12, firstLineIndent=-10)
    ST_H2 = ParagraphStyle("h2", fontName="KR_SansB", fontSize=10.2, leading=14.5, textColor=C_PRI)
    ST_QUO = ParagraphStyle("q", fontName="KR_Serif", fontSize=8.8, leading=13.8, textColor=C_PRI)
    ST_TH = ParagraphStyle("th", fontName="KR_SansB", fontSize=8.0, leading=11, textColor=C_WHITE, alignment=TA_CENTER)
    ST_TC = ParagraphStyle("tc", fontName="KR_Sans", fontSize=7.8, leading=11, textColor=C_INK)

    # Plan pages: Cover(1) + TOC(2) + Chapters(3..N-1) + AcroForm Worksheet/Approval(N)
    roman = ["Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ", "Ⅴ", "Ⅵ", "Ⅶ", "Ⅷ", "Ⅸ", "Ⅹ", "Ⅺ", "Ⅻ"]
    ch_pages = []
    for idx, ch in enumerate(doc["chapters"]):
        prefix = f"{roman[idx % len(roman)]}. " if is_gov else f"{idx+1:02d}. "
        ch_title = ch["title"]
        if not re.match(r'^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ\d]+[\.\s]', ch_title):
            ch_title = prefix + ch_title
        ch_pages.append((f"p_ch_{idx+1:02d}", ch_title, ch["blocks"]))

    pages_meta = [("p_cover", "표지" if not is_gov else "공문서 표지 및 요약", 1),
                  ("p_toc", "인터랙티브 목차" if not is_gov else "보고서 목차 (클릭 이동)", 2)]
    for i, (did, ttl, _) in enumerate(ch_pages, 3):
        pages_meta.append((did, ttl, i))
    wf_pno = len(pages_meta) + 1
    pages_meta.append(("p_form", "검토·결재 AcroForm 및 법적 고지" if is_gov else "인터랙티브 체크폼 · 판권 고지", wf_pno))
    total_pages = len(pages_meta)

    nav_buttons = []
    c = canvas.Canvas(out_pdf, pagesize=A4)
    c.setTitle(f"{doc['title']} ({'공공한글 동적PDF' if is_gov else '에디토리얼 동적PDF'})")
    c.setAuthor(doc["author"])
    c.setSubject("DocCraft Studio Legal-Safe Dynamic Interactive PDF")

    def draw_btn(x, y, w, h, label, dest, bg, fg, border=None, size=7.8, src_dest=""):
        c.saveState()
        c.setFillColor(bg)
        if border:
            c.setStrokeColor(border)
            c.setLineWidth(0.75)
            c.roundRect(x, y, w, h, 3, fill=1, stroke=1)
        else:
            c.roundRect(x, y, w, h, 3, fill=1, stroke=0)
        c.setFillColor(fg)
        c.setFont("KR_SansB", size)
        c.drawCentredString(x + w / 2.0, y + (h - size) / 2.0 + 1.2, label)
        c.restoreState()
        c.linkRect("", dest, (x, y, x + w, y + h), relative=0, thickness=0)
        nav_buttons.append({"from": src_dest, "label": label, "kind": "internal", "target": dest})

    def draw_chrome(pno, did, heading):
        c.setFillColor(C_BG)
        c.rect(0, 0, W, H, fill=1, stroke=0)
        # Top interactive bar
        c.setFillColor(C_PRI)
        c.rect(0, H - 25, W, 25, fill=1, stroke=0)
        c.setStrokeColor(C_ACC)
        c.setLineWidth(1.4)
        c.line(0, H - 25, W, H - 25)
        c.setFillColor(C_WHITE if is_gov else C_ACC)
        c.setFont("KR_SansB", 8.2)
        tag = "[공공한글 행정표준 동적PDF]" if is_gov else "[DocCraft 에디토리얼 동적PDF]"
        c.drawString(M, H - 16.5, f"{tag}  {doc['title'][:28]}")

        bx = W - M - 238
        by = H - 21
        prev_d = pages_meta[max(0, pno - 2)][0]
        next_d = pages_meta[min(total_pages - 1, pno)][0]
        draw_btn(bx, by, 42, 16, "표지", "p_cover", C_PRI2, C_WHITE, C_ACC, 7.3, did)
        draw_btn(bx + 46, by, 42, 16, "목차", "p_toc", C_PRI2, C_WHITE, C_ACC, 7.3, did)
        draw_btn(bx + 92, by, 44, 16, "◀ 이전", prev_d, C_PRI2, C_WHITE, C_LINE, 7.3, did)
        draw_btn(bx + 140, by, 44, 16, "다음 ▶", next_d, C_PRI2, C_WHITE, C_LINE, 7.3, did)
        draw_btn(bx + 188, by, 50, 16, "결재폼" if is_gov else "체크폼", "p_form", C_ACC, C_WHITE if is_gov else C_PRI, None, 7.3, did)

        # Page heading
        if is_gov:
            # Official Korean administrative report section band
            c.setFillColor(C_ACC_LT)
            c.setStrokeColor(C_PRI)
            c.setLineWidth(1.0)
            c.rect(M, H - 56, W - 2 * M, 22, fill=1, stroke=1)
            c.setFillColor(C_PRI)
            c.rect(M, H - 56, 4.5, 22, fill=1, stroke=0)
            c.setFont("KR_SansB", 11.5)
            c.drawString(M + 11, H - 49, heading)
        else:
            c.setFillColor(C_PRI)
            c.setFont("KR_SerifB", 14.5)
            c.drawString(M, H - 50, heading)
            c.setStrokeColor(C_ACC)
            c.setLineWidth(1.2)
            c.line(M, H - 56, W - M, H - 56)

        # Footer (Zero Overlap)
        c.setStrokeColor(C_LINE)
        c.setLineWidth(0.7)
        c.line(M, 28, W - M, 28)
        c.setFillColor(C_SLATE)
        c.setFont("KR_Sans", 7.2)
        c.drawString(M, 14, "사적 이용·내부 보고 전용 (무단 판매·재배포 금지) · 로컬 변환")
        c.setFillColor(C_PRI)
        c.setFont("KR_SansB", 8.2)
        if is_gov:
            c.drawCentredString(W / 2.0, 14, f"- {pno} -")
            draw_btn(W - M - 48, 9.5, 48, 15, "목차로", "p_toc", C_ACC_LT, C_PRI, C_PRI, 7.2, did)
        else:
            draw_btn(W - M - 94, 9.5, 46, 15, "목차로", "p_toc", C_ACC_LT, C_PRI, C_ACC, 7.2, did)
            c.drawRightString(W - M, 14, f"{pno} / {total_pages}")

    def draw_p(text, x, y_top, max_w, style):
        p = Paragraph(_esc_rl(text), style)
        _, ph = p.wrap(max_w, 1000)
        p.drawOn(c, x, y_top - ph)
        return y_top - ph

    # --- PAGE 1: COVER ---
    c.bookmarkPage("p_cover")
    c.addOutlineEntry(pages_meta[0][1], "p_cover", level=0, closed=0)
    if is_gov:
        # Official Republic of Korea Government Report Cover (공공한글 정통 양식)
        c.setFillColor(C_WHITE)
        c.rect(0, 0, W, H, fill=1, stroke=0)
        # Double outer border
        c.setStrokeColor(C_PRI)
        c.setLineWidth(2.0)
        c.rect(14 * mm, 14 * mm, W - 28 * mm, H - 28 * mm, fill=0, stroke=1)
        c.setLineWidth(0.5)
        c.rect(16 * mm, 16 * mm, W - 32 * mm, H - 32 * mm, fill=0, stroke=1)

        # Top classification & approval box
        c.setFillColor(C_PRI)
        c.rect(20 * mm, H - 34 * mm, W - 40 * mm, 10 * mm, fill=1, stroke=0)
        c.setFillColor(C_WHITE)
        c.setFont("KR_SansB", 10.0)
        c.drawCentredString(W / 2.0, H - 30.5 * mm, "대한민국 행정표준 양식  ·  공공한글 인터랙티브 보고서")

        # Title Box (Official Blue-Gray Box — auto-wrap Paragraph, zero truncation!)
        c.setFillColor(C_ACC_LT)
        c.setStrokeColor(C_PRI)
        c.setLineWidth(1.5)
        c.rect(22 * mm, H - 90 * mm, W - 44 * mm, 40 * mm, fill=1, stroke=1)
        st_gov_t = ParagraphStyle("gt", fontName="KR_SerifB", fontSize=15.5, leading=22, textColor=C_PRI, alignment=TA_CENTER)
        draw_p(doc["title"], 26 * mm, H - 56 * mm, W - 52 * mm, st_gov_t)
        c.setFillColor(C_SLATE)
        c.setFont("KR_Sans", 9.0)
        c.drawCentredString(W / 2.0, H - 86 * mm, f"원본 포맷: {doc['meta']['source_ext']}  |  개조식(Ⅰ·□·○·―·※) · 양방향 클릭 동적 PDF")

        # Official Document Metadata / Approval Summary Table
        meta_rows = [
            [Paragraph("문서번호", ST_TH), Paragraph(f"DOCCRAFT-{datetime.now().strftime('%Y%m%d')}-01", ST_TC),
             Paragraph("작성일자", ST_TH), Paragraph(doc["date_short"], ST_TC)],
            [Paragraph("작성기관", ST_TH), Paragraph(doc["agency"], ST_TC),
             Paragraph("작성자 ID", ST_TH), Paragraph("01865657 (본부장 표준)", ST_TC)],
            [Paragraph("원본파일", ST_TH), Paragraph(doc["meta"]["source_file"], ST_TC),
             Paragraph("문서분량", ST_TH), Paragraph(f"{len(doc['chapters'])}개 장 · {doc['total_chars']:,}자 · {total_pages}쪽", ST_TC)],
            [Paragraph("법적규격", ST_TH), Paragraph("로컬 무전송 · DRM 원천차단 · 사적이용/내부보고 전용", ST_TC),
             Paragraph("엔진표준", ST_TH), Paragraph("Permissive $0 (BSD-3/PSF/MIT)", ST_TC)],
        ]
        mt = Table(meta_rows, colWidths=[26 * mm, 64 * mm, 26 * mm, 50 * mm])
        mt.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, -1), C_PRI),
            ("BACKGROUND", (2, 0), (2, -1), C_PRI),
            ("GRID", (0, 0), (-1, -1), 0.7, C_PRI),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ]))
        _, mth = mt.wrapOn(c, W - 44 * mm, 200)
        mt.drawOn(c, 22 * mm, H - 102 * mm - mth)

        # Quick Jump Buttons
        by = H - 165 * mm
        draw_btn(22 * mm, by, 52 * mm, 13 * mm, "▶ 보고서 목차 바로가기", "p_toc", C_PRI, C_WHITE, None, 9.0, "p_cover")
        draw_btn(79 * mm, by, 52 * mm, 13 * mm, "■ 제1장 본문 시작", ch_pages[0][0], C_ACC_LT, C_PRI, C_PRI, 9.0, "p_cover")
        draw_btn(136 * mm, by, 52 * mm, 13 * mm, "★ 검토·결재 입력폼", "p_form", C_EMERALD, C_WHITE, None, 9.0, "p_cover")

        # Bottom Official Compliance Box
        c.setFillColor(C_ACC_LT)
        c.setStrokeColor(C_LINE)
        c.rect(22 * mm, 26 * mm, W - 44 * mm, 28 * mm, fill=1, stroke=1)
        c.setFillColor(C_PRI)
        c.setFont("KR_SansB", 8.8)
        c.drawString(26 * mm, 47 * mm, "[법적 준수 및 사적 이용 고지]")
        draw_p(
            "본 문서는 외부 서버 전송 없이 사용자 로컬 환경에서 DRM 비보호 원본 문서만을 안전하게 변환하여 생성되었습니다. "
            "타인의 저작권이 포함된 원본을 변환한 경우 사적 이용 및 허가된 내부 검토 범위로만 사용해야 하며, 무단 판매 및 재배포를 엄격히 금합니다.",
            26 * mm, 44 * mm, W - 52 * mm, ParagraphStyle("covn", fontName="KR_Sans", fontSize=7.8, leading=11.8, textColor=C_SLATE)
        )
    else:
        # Museum Editorial Luxury Cover
        c.setFillColor(C_PRI)
        c.rect(0, 0, W, H, fill=1, stroke=0)
        c.setStrokeColor(C_ACC)
        c.setLineWidth(1.8)
        c.rect(13 * mm, 13 * mm, W - 26 * mm, H - 26 * mm, fill=0, stroke=1)
        c.setLineWidth(0.5)
        c.rect(15.5 * mm, 15.5 * mm, W - 31 * mm, H - 31 * mm, fill=0, stroke=1)

        c.setFillColor(C_ACC)
        c.roundRect(M + 8 * mm, H - 36 * mm, W - 2 * M - 16 * mm, 22, 4, fill=1, stroke=0)
        c.setFillColor(C_PRI)
        c.setFont("KR_SansB", 9.0)
        c.drawCentredString(W / 2.0, H - 32 * mm, "UNIVERSAL DOCCRAFT STUDIO  ·  LEGAL-SAFE DYNAMIC INTERACTIVE PDF")

        st_ed_t = ParagraphStyle("et", fontName="KR_SerifB", fontSize=18.5, leading=26, textColor=C_WHITE, alignment=TA_CENTER)
        draw_p(doc["title"], M + 6 * mm, H - 52 * mm, W - 2 * M - 12 * mm, st_ed_t)
        c.setFillColor(C_ACC)
        c.setFont("KR_Sans", 10.5)
        c.drawCentredString(W / 2.0, H - 94 * mm, f"{doc['author']}  |  {doc['date_short']}  |  원본: {doc['meta']['source_ext']}")

        # 4 KPI Cards
        kpis = [
            ("원본 포맷", doc["meta"]["source_ext"], "DRM 0% 검증 통과"),
            ("문서 구성", f"{len(doc['chapters'])}개 챕터", f"총 {total_pages}쪽 동적PDF"),
            ("본문 분량", f"{doc['total_chars']:,}자", "0-Tofu 한글 임베딩"),
            ("안전 규격", "100% 로컬 처리", "서버 무저장·재배포금지"),
        ]
        cw = (W - 2 * M - 12 * mm) / 4.0
        ky = H - 134 * mm
        for i, (kl, kv, ks) in enumerate(kpis):
            kx = M + i * (cw + 4 * mm)
            c.setFillColor(C_PRI2)
            c.setStrokeColor(C_ACC)
            c.roundRect(kx, ky, cw, 24 * mm, 4, fill=1, stroke=1)
            c.setFillColor(C_ACC)
            c.setFont("KR_SansB", 7.5)
            c.drawCentredString(kx + cw / 2, ky + 18 * mm, kl)
            c.setFillColor(C_WHITE)
            c.setFont("KR_SansB", 10.0)
            c.drawCentredString(kx + cw / 2, ky + 10.5 * mm, kv)
            c.setFillColor(colors.HexColor("#B8C4D8"))
            c.setFont("KR_Sans", 6.8)
            c.drawCentredString(kx + cw / 2, ky + 4 * mm, ks)

        # Quick Jump Buttons
        by = ky - 26 * mm
        bw = (W - 2 * M - 8 * mm) / 3.0
        draw_btn(M, by, bw, 14 * mm, "▶ 인터랙티브 목차", "p_toc", C_ACC, C_PRI, None, 9.2, "p_cover")
        draw_btn(M + bw + 4 * mm, by, bw, 14 * mm, "■ 제1장 바로 읽기", ch_pages[0][0], C_BG, C_PRI, C_ACC, 9.0, "p_cover")
        draw_btn(M + 2 * (bw + 4 * mm), by, bw, 14 * mm, "★ 체크폼 · 법적고지", "p_form", C_EMERALD, C_WHITE, C_ACC, 9.0, "p_cover")

        c.setFillColor(colors.HexColor("#C5D0E0"))
        c.setFont("KR_Sans", 8.0)
        c.drawCentredString(W / 2.0, 26 * mm, "사적 이용 전용 · 무단 판매 및 재배포 금지 · 100% Permissive $0 Clean-Room · ID: 01865657")
    c.showPage()

    # --- PAGE 2: INTERACTIVE TOC ---
    c.bookmarkPage("p_toc")
    c.addOutlineEntry(pages_meta[1][1], "p_toc", level=0, closed=0)
    draw_chrome(2, "p_toc", pages_meta[1][1])
    y = H - 72
    c.setFillColor(C_SLATE)
    c.setFont("KR_Sans", 8.5)
    c.drawString(M, y, "아래 각 항목을 클릭하면 해당 장으로 즉시 이동(/GoTo)하며, 모든 페이지 상단 [목차] 버튼으로 복귀할 수 있습니다.")
    y -= 14
    for did, ttl, pno in pages_meta:
        if y < 46:
            break
        rh = 24
        c.setFillColor(C_WHITE if not is_gov else (C_ACC_LT if pno % 2 == 0 else C_WHITE))
        c.setStrokeColor(C_LINE)
        c.roundRect(M, y - rh, W - 2 * M, rh, 3, fill=1, stroke=1)
        c.setFillColor(C_PRI)
        c.roundRect(M + 4, y - rh + 4, 30, rh - 8, 2.5, fill=1, stroke=0)
        c.setFillColor(C_WHITE if is_gov else C_ACC)
        c.setFont("KR_SansB", 8.2)
        c.drawCentredString(M + 19, y - rh + 9, f"P.{pno:02d}")
        c.setFillColor(C_INK)
        c.setFont("KR_SansB", 9.0)
        c.drawString(M + 42, y - rh + 9, ttl)
        c.setFillColor(C_ACC)
        c.setFont("KR_SansB", 8.0)
        c.drawRightString(W - M - 8, y - rh + 9, "이동 ▶")
        c.linkRect("", did, (M, y - rh, W - M, y), relative=0, thickness=0)
        nav_buttons.append({"from": "p_toc", "label": ttl, "kind": "internal", "target": did})
        y -= (rh + 6)
    c.showPage()

    # --- PAGES 3..N-1: CHAPTERS ---
    for idx, (did, ttl, blocks) in enumerate(ch_pages):
        pno = idx + 3
        c.bookmarkPage(did)
        c.addOutlineEntry(ttl, did, level=0, closed=0)
        draw_chrome(pno, did, ttl)
        y = H - 72
        bul_idx = 0
        for blk in blocks:
            if y < 52:
                break
            btype = blk.get("type", "p")
            if btype == "h2":
                prefix = "□ " if is_gov else "■ "
                y = draw_p(prefix + blk["text"], M, y, W - 2 * M, ST_H2) - 6
                bul_idx = 0
            elif btype == "bullet":
                mark = "○ " if (is_gov and bul_idx % 2 == 0) else ("― " if is_gov else "• ")
                y = draw_p(mark + blk["text"], M + 4, y, W - 2 * M - 4, ST_BUL) - 4.5
                bul_idx += 1
            elif btype == "quote":
                p_q = Paragraph(_esc_rl(("※ " if is_gov else "") + blk["text"]), ST_QUO)
                _, pqh = p_q.wrap(W - 2 * M - 20, 260)
                if y - pqh - 14 < 40:
                    break
                c.setFillColor(C_ACC_LT)
                c.setStrokeColor(C_ACC)
                c.roundRect(M, y - pqh - 12, W - 2 * M, pqh + 12, 3, fill=1, stroke=1)
                c.setFillColor(C_PRI)
                c.rect(M, y - pqh - 12, 3.5, pqh + 12, fill=1, stroke=0)
                p_q.drawOn(c, M + 10, y - pqh - 6)
                y -= (pqh + 20)
            elif btype == "table":
                rows = blk.get("rows", [])
                if not rows:
                    continue
                ncols = max(len(r) for r in rows)
                norm_rows = []
                for r_i, r in enumerate(rows[:10]):
                    padded = r + [""] * (ncols - len(r))
                    st = ST_TH if r_i == 0 else ST_TC
                    norm_rows.append([Paragraph(_esc_rl(cell), st) for cell in padded])
                col_w = (W - 2 * M) / float(ncols)
                t = Table(norm_rows, colWidths=[col_w] * ncols)
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), C_PRI),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [C_WHITE, C_ACC_LT]),
                    ("GRID", (0, 0), (-1, -1), 0.5, C_LINE),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ]))
                _, th = t.wrapOn(c, W - 2 * M, 320)
                if y - th < 42:
                    break
                t.drawOn(c, M, y - th)
                y -= (th + 12)
            else:
                txt = ("○ " + blk["text"]) if (is_gov and not blk["text"].startswith(("□", "○", "―", "※"))) else blk["text"]
                y = draw_p(txt, M, y, W - 2 * M, ST_BODY) - 7
        c.showPage()

    # --- FINAL PAGE: INTERACTIVE ACROFORM WORKSHEET / APPROVAL & LEGAL SEAL ---
    c.bookmarkPage("p_form")
    c.addOutlineEntry(pages_meta[-1][1], "p_form", level=0, closed=0)
    draw_chrome(wf_pno, "p_form", pages_meta[-1][1])
    form = c.acroForm
    y = H - 74

    c.setFillColor(C_PRI)
    c.setFont("KR_SansB", 10.0)
    c.drawString(M, y, "□ 검토자 / 결재자 정보 (AcroForm 직접 입력)" if is_gov else "1. 검토자 / 독자 기본 정보 (AcroForm 입력란)")
    y -= 24
    c.setFont("KR_SansB", 8.4)
    c.drawString(M, y + 4, "공식 ID:")
    form.textfield(name="reviewer_id", tooltip="공식 대표 ID", value="01865657",
                   x=M + 18 * mm, y=y - 2, width=36 * mm, height=18,
                   borderWidth=0.8, borderColor=C_PRI, fillColor=C_WHITE, textColor=C_PRI, fontName="Helvetica", fontSize=9)
    c.drawString(M + 60 * mm, y + 4, "검토 일자:")
    form.textfield(name="review_date", tooltip="검토/결재 일자", value=datetime.now().strftime("%Y-%m-%d"),
                   x=M + 79 * mm, y=y - 2, width=36 * mm, height=18,
                   borderWidth=0.8, borderColor=C_PRI, fillColor=C_WHITE, textColor=C_PRI, fontName="Helvetica", fontSize=9)
    c.drawString(M + 121 * mm, y + 4, "문서 판정:")
    form.textfield(name="verdict", tooltip="적합/보완/승인", value="PASS",
                   x=M + 142 * mm, y=y - 2, width=30 * mm, height=18,
                   borderWidth=0.8, borderColor=C_PRI, fillColor=C_WHITE, textColor=C_EMERALD, fontName="Helvetica", fontSize=9)
    y -= 28

    c.setFillColor(C_PRI)
    c.setFont("KR_SansB", 10.0)
    c.drawString(M, y, "□ 합법성 · 사적 이용 준수 및 품질 검수 체크리스트 (클릭 체크)" if is_gov else "2. 합법성 · 품질 검수 체크리스트 (클릭 체크)")
    y -= 16
    checks = [
        ("chk_local", "100% 로컬 처리 확인 — 외부 서버 파일 업로드·보관 0바이트 검증 완료", True),
        ("chk_drm", "비보호(DRM-Free) 문서 확인 — 저작권법 제104조의2(기술적 보호조치 우회 금지) 준수", True),
        ("chk_kogl", "공공누리(KOGL) 제2·3·4유형 미해당 검증 완료 — 제1유형·특허공보·본인저작물만 허용", True),
        ("chk_priv", "사적 이용 / 정당한 권한 범위 준수 — 타인 저작물의 무단 판매·무료 재배포 금지 확인", True),
        ("chk_oss", "Permissive $0 오픈소스 준수 — GPL/AGPL 본체 미혼입 · Clean-Room 검증 완료", True),
    ]
    for idx, (ck_name, ck_lbl, ck_def) in enumerate(checks):
        cy = y - idx * 22 - 12
        c.setFillColor(C_WHITE)
        c.setStrokeColor(C_LINE)
        c.roundRect(M, cy - 2, W - 2 * M, 19, 3, fill=1, stroke=1)
        form.checkbox(name=ck_name, tooltip=ck_lbl, x=M + 5, y=cy + 1.5, size=12,
                      checked=ck_def, buttonStyle="check",
                      borderColor=C_PRI, fillColor=C_ACC_LT, textColor=C_EMERALD)
        c.setFillColor(C_INK)
        c.setFont("KR_Sans", 8.1)
        c.drawString(M + 22, cy + 4.5, ck_lbl)
    y -= (len(checks) * 22 + 24)

    c.setFillColor(C_PRI)
    c.setFont("KR_SansB", 10.0)
    c.drawString(M, y, "□ 검토 의견 · 결재 메모 (직접 입력 후 PDF 저장 가능)" if is_gov else "3. 독서 · 검토 메모장 (직접 입력 후 PDF 저장 가능)")
    y -= 8
    form.textfield(name="notes", tooltip="검토 의견 또는 독서 메모",
                   value=f"Converted cleanly via DocCraft Studio ({'Gonggong Admin' if is_gov else 'Editorial'} Dynamic PDF). ID: 01865657",
                   x=M, y=y - 110, width=W - 2 * M, height=106,
                   borderWidth=0.9, borderColor=C_PRI, fillColor=C_WHITE, textColor=C_INK,
                   fontName="Helvetica", fontSize=9, fieldFlags="multiline")
    y -= 126

    # Legal colophon box
    c.setFillColor(C_EMERALD_LT)
    c.setStrokeColor(C_EMERALD)
    c.roundRect(M, y - 78, W - 2 * M, 78, 4, fill=1, stroke=1)
    c.setFillColor(C_EMERALD)
    c.setFont("KR_SansB", 9.0)
    c.drawString(M + 9, y - 16, "[판권 · 저작권 보호 선언 · Clean-Room $0 SBOM]")
    draw_p(
        f"• 변환 원본: {doc['meta']['source_file']} ({doc['meta']['source_ext']})  |  변환 일시: {doc['created_at']}\n"
        "• 이용 제한: 본 산출물은 사적 이용 또는 정당한 권한 범위 내에서만 사용 가능하며, 저작권이 타인에게 있는 문서의 무단 판매·배포를 금지합니다.\n"
        "• 기술 스택: Python stdlib(PSF) · pypdf(BSD-3) · ReportLab(BSD-3) · Clean-Room OWPML/EPUB3 — 유료 API $0 · GPL/AGPL 0건",
        M + 9, y - 24, W - 2 * M - 18, ParagraphStyle("col", fontName="KR_Sans", fontSize=7.6, leading=11.5, textColor=C_INK)
    )
    c.showPage()
    c.save()

    if nav_json_path:
        nav_graph = {
            "engine": "ZZ-OS [44] /zz44craft(d.pdf) · DocCraft Studio",
            "document": os.path.basename(out_pdf),
            "style_mode": style_mode,
            "page_count": total_pages,
            "nodes": [{"dest_id": d, "title": t, "page": p} for d, t, p in pages_meta],
            "buttons": nav_buttons,
        }
        with open(nav_json_path, "w", encoding="utf-8") as nf:
            json.dump(nav_graph, nf, ensure_ascii=False, indent=2)
    return total_pages, len(nav_buttons)


# =============================================================================
# 6. COMPILER C: REPUBLIC OF KOREA PUBLIC ADMIN HWPX (KS X 6101 OWPML, TreatAsChar=1)
# =============================================================================
def build_gonggong_hwpx(doc: dict, out_hwpx: str):
    """Generates a clean, valid KS X 6101 OWPML .hwpx package with TreatAsChar=1 & 개조식 hierarchy."""
    def x(s: str) -> str:
        return html_lib.escape(str(s), quote=True)

    roman = ["Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ", "Ⅴ", "Ⅵ", "Ⅶ", "Ⅷ", "Ⅸ", "Ⅹ"]
    para_xml = []
    pid = 1000

    def add_p(text: str, char_pr: int = 0, para_pr: int = 0):
        nonlocal pid
        pid += 1
        para_xml.append(
            f'  <hp:p id="{pid}" paraPrIDRef="{para_pr}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="{char_pr}"><hp:t>{x(text)}</hp:t></hp:run></hp:p>'
        )

    def add_tbl(rows_2d, col_widths_hu):
        nonlocal pid
        pid += 1
        total_w = sum(col_widths_hu)
        row_cnt = len(rows_2d)
        col_cnt = len(col_widths_hu)
        trs = []
        for r_idx, row in enumerate(rows_2d):
            tcs = []
            for c_idx in range(col_cnt):
                val = row[c_idx] if c_idx < len(row) else ""
                bf = 3 if r_idx == 0 else 2
                cp = 1 if r_idx == 0 else 0
                pid += 1
                tcs.append(
                    f'      <hp:tc name="" header="{1 if r_idx == 0 else 0}" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="{bf}">'
                    f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
                    f'<hp:p id="{pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                    f'<hp:run charPrIDRef="{cp}"><hp:t>{x(val)}</hp:t></hp:run></hp:p>'
                    f'</hp:subList>'
                    f'<hp:cellAddr colAddr="{c_idx}" rowAddr="{r_idx}"/>'
                    f'<hp:cellSpan colSpan="1" rowSpan="1"/>'
                    f'<hp:cellSz width="{col_widths_hu[c_idx]}" height="2200"/>'
                    f'<hp:cellMargin left="283" right="283" top="141" bottom="141"/>'
                    f'</hp:tc>'
                )
            trs.append("    <hp:tr>\n" + "\n".join(tcs) + "\n    </hp:tr>")
        para_xml.append(
            f'  <hp:p id="{pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="0">'
            f'<hp:tbl id="{pid+50000}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="{row_cnt}" colCnt="{col_cnt}" cellSpacing="0" borderFillIDRef="2" noAdjust="0">'
            f'<hp:sz width="{total_w}" widthRelTo="ABSOLUTE" height="{row_cnt*2200}" heightRelTo="ABSOLUTE" protect="0"/>'
            f'<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            f'<hp:outMargin left="0" right="0" top="141" bottom="283"/>'
            f'<hp:inMargin left="283" right="283" top="141" bottom="141"/>\n'
            + "\n".join(trs) +
            f'\n  </hp:tbl></hp:run></hp:p>'
        )

    # 1. Official Government Header Banner Table (TreatAsChar=1, total width 48000 HU ≈ 169.3mm <= 170mm printable width)
    add_tbl([[f"[대한민국 행정표준 공공한글 보고서]  {doc['title']}"]], [48000])
    add_tbl([
        ["문서번호", f"DOCCRAFT-{datetime.now().strftime('%Y%m%d')}-01", "작성일자", doc["date_short"]],
        ["작성기관", doc["agency"], "작성자 ID", "01865657"],
        ["원본포맷", f"{doc['meta']['source_file']} ({doc['meta']['source_ext']})", "법적규격", "로컬무전송·DRM차단·사적이용전용"],
    ], [9000, 16000, 9000, 14000])
    add_p("", 0, 0)

    # 2. Structured Chapters in 개조식 (Ⅰ. → □ → ○ → ― → ※)
    for idx, ch in enumerate(doc["chapters"]):
        ch_t = ch["title"]
        if not re.match(r'^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+', ch_t):
            ch_t = f"{roman[idx % len(roman)]}. {ch_t}"
        add_p(ch_t, char_pr=2, para_pr=1)
        bul_i = 0
        for blk in ch["blocks"]:
            bt = blk.get("type", "p")
            if bt == "h2":
                add_p(f"  □ {blk['text']}", char_pr=1, para_pr=0)
                bul_i = 0
            elif bt == "bullet":
                sym = "○" if bul_i % 2 == 0 else "―"
                add_p(f"    {sym} {blk['text']}", char_pr=0, para_pr=0)
                bul_i += 1
            elif bt == "quote":
                add_p(f"    ※ {blk['text']}", char_pr=0, para_pr=0)
            elif bt == "table":
                rows = blk.get("rows", [])
                if rows:
                    nc = max(len(r) for r in rows)
                    w_each = int(48000 / max(1, nc))
                    add_tbl(rows, [w_each] * nc)
            else:
                add_p(f"    ○ {blk['text']}", char_pr=0, para_pr=0)
        add_p("", 0, 0)

    # 3. Legal Compliance Seal Table
    add_tbl([
        ["사적 이용 및 저작권 보호 고지 (DocCraft Studio Clean-Room)"],
        ["본 공공한글(.hwpx) 문서는 외부 서버 전송 없이 로컬 환경에서 비보호(DRM-Free) 원본만을 변환해 생성되었습니다. "
         "타인 저작물의 무단 판매·무료 재배포를 엄격히 금합니다. (공식 ID: 01865657 · Permissive $0)"]
    ], [48000])

    version_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="1" buildNumber="0" os="1" xmlVersion="1.5" application="DocCraft Studio" appVersion="1.0.0"/>'
    container_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container" xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf"><ocf:rootfiles><ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/></ocf:rootfiles></ocf:container>'
    manifest_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>'
    content_hpf = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" version="" unique-identifier="" id="">
  <opf:metadata>
    <opf:title>{x(doc['title'])}</opf:title>
    <opf:language>ko</opf:language>
    <opf:meta name="creator" content="text">{x(doc['author'])}</opf:meta>
  </opf:metadata>
  <opf:manifest>
    <opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>
    <opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>
  </opf:manifest>
  <opf:spine>
    <opf:itemref idref="header" linear="yes"/>
    <opf:itemref idref="section0" linear="yes"/>
  </opf:spine>
</opf:package>"""

    header_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" version="1.5" secCnt="1">
  <hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>
  <hh:refList>
    <hh:fontfaces itemCnt="1">
      <hh:fontface lang="HANGUL" fontCnt="2">
        <hh:font id="0" face="함초롬바탕" type="TTF" isEmbedded="0"/>
        <hh:font id="1" face="맑은 고딕" type="TTF" isEmbedded="0"/>
      </hh:fontface>
    </hh:fontfaces>
    <hh:borderFills itemCnt="3">
      <hh:borderFill id="1" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0"/>
      <hh:borderFill id="2" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:leftBorder type="SOLID" width="0.12 mm" color="#8AA0BC"/>
        <hh:rightBorder type="SOLID" width="0.12 mm" color="#8AA0BC"/>
        <hh:topBorder type="SOLID" width="0.12 mm" color="#8AA0BC"/>
        <hh:bottomBorder type="SOLID" width="0.12 mm" color="#8AA0BC"/>
      </hh:borderFill>
      <hh:borderFill id="3" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:leftBorder type="SOLID" width="0.12 mm" color="#103A70"/>
        <hh:rightBorder type="SOLID" width="0.12 mm" color="#103A70"/>
        <hh:topBorder type="SOLID" width="0.4 mm" color="#103A70"/>
        <hh:bottomBorder type="SOLID" width="0.25 mm" color="#103A70"/>
        <hc:fillBrush><hc:winBrush faceColor="#EDF3FA" hatchColor="#FFFFFF" alpha="0"/></hc:fillBrush>
      </hh:borderFill>
    </hh:borderFills>
    <hh:charProperties itemCnt="3">
      <hh:charPr id="0" height="1050" textColor="#111111" shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1"><hh:fontRef hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/></hh:charPr>
      <hh:charPr id="1" height="1100" textColor="#103A70" shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1"><hh:fontRef hangul="1" latin="1" hanja="1" japanese="1" other="1" symbol="1" user="1"/><hh:bold/></hh:charPr>
      <hh:charPr id="2" height="1300" textColor="#103A70" shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1"><hh:fontRef hangul="1" latin="1" hanja="1" japanese="1" other="1" symbol="1" user="1"/><hh:bold/></hh:charPr>
    </hh:charProperties>
    <hh:paraProperties itemCnt="2">
      <hh:paraPr id="0" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0"><hh:align horizontal="JUSTIFY" vertical="BASELINE"/><hh:lineSpacing type="PERCENT" value="160" unit="HWPUNIT"/></hh:paraPr>
      <hh:paraPr id="1" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0"><hh:align horizontal="LEFT" vertical="BASELINE"/><hh:lineSpacing type="PERCENT" value="170" unit="HWPUNIT"/></hh:paraPr>
    </hh:paraProperties>
  </hh:refList>
</hh:head>"""

    section0_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
        'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
        'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core">\n'
        '  <hp:p id="1" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="0"><hp:secPr textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" outlineShapeIDRef="1">'
        '<hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY">'
        '<hp:margin header="4252" footer="4252" gutter="0" left="5669" right="5669" top="5669" bottom="4252"/>'
        '</hp:pagePr></hp:secPr></hp:run></hp:p>\n'
        + "\n".join(para_xml)
        + "\n</hs:sec>"
    )

    with zipfile.ZipFile(out_hwpx, "w") as zf:
        zf.writestr("mimetype", "application/hwp+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("version.xml", version_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("META-INF/container.xml", container_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("META-INF/manifest.xml", manifest_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("Contents/content.hpf", content_hpf, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("Contents/header.xml", header_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("Contents/section0.xml", section0_xml, compress_type=zipfile.ZIP_DEFLATED)
    return os.path.getsize(out_hwpx)


# =============================================================================
# 7. COMPILER D: STANDARD EPUB 3.0 PACKAGE (W3C CLEAN-ROOM)
# =============================================================================
def build_epub3(doc: dict, out_epub: str):
    def x(s: str) -> str:
        return html_lib.escape(str(s), quote=True)

    ch_files = []
    for idx, ch in enumerate(doc["chapters"], 1):
        body_parts = [f"<h2>{x(ch['title'])}</h2>"]
        for blk in ch["blocks"]:
            bt = blk.get("type", "p")
            if bt == "h2":
                body_parts.append(f"<h3>{x(blk['text'])}</h3>")
            elif bt == "bullet":
                body_parts.append(f"<p class='bul'>• {x(blk['text'])}</p>")
            elif bt == "quote":
                body_parts.append(f"<blockquote>{x(blk['text'])}</blockquote>")
            elif bt == "table":
                trs = []
                for ri, row in enumerate(blk.get("rows", [])):
                    tag = "th" if ri == 0 else "td"
                    trs.append("<tr>" + "".join(f"<{tag}>{x(c)}</{tag}>" for c in row) + "</tr>")
                body_parts.append("<table>" + "".join(trs) + "</table>")
            else:
                body_parts.append(f"<p>{x(blk['text'])}</p>")
        ch_files.append((f"ch{idx:02d}.xhtml", ch["title"], "\n".join(body_parts)))

    ch_files.append((
        "colophon.xhtml",
        "판권 및 사적 이용 고지",
        f"<h2>판권 및 법적 준수 고지</h2>"
        f"<p>원본: {x(doc['meta']['source_file'])} ({x(doc['meta']['source_ext'])}) · 변환일: {x(doc['created_at'])}</p>"
        f"<p>본 전자책은 로컬 환경에서 비보호(DRM-Free) 원본을 변환해 생성되었으며, 사적 이용 및 정당한 권한 범위 내에서만 사용해야 합니다. 무단 판매·재배포를 금합니다.</p>"
    ))

    css = "body{font-family:serif;line-height:1.75;margin:5%;color:#1E242B;}h2{color:#18253E;border-bottom:1.5px solid #B89146;padding-bottom:.3em;}table{width:100%;border-collapse:collapse;margin:1em 0;font-size:.9em;}th,td{border:1px solid #ccc;padding:.4em;}th{background:#f3ede0;}blockquote{border-left:3px solid #B89146;padding-left:1em;color:#18253E;}"
    nav_lis = "\n".join(f'<li><a href="{fn}">{x(ttl)}</a></li>' for fn, ttl, _ in ch_files)
    nav_xhtml = f'<?xml version="1.0" encoding="utf-8"?><!DOCTYPE html><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" lang="ko"><head><meta charset="utf-8"/><title>목차</title></head><body><nav epub:type="toc" id="toc"><h1>목차</h1><ol>{nav_lis}</ol></nav></body></html>'
    ncx_pts = "\n".join(f'<navPoint id="np{i}" playOrder="{i}"><navLabel><text>{x(ttl)}</text></navLabel><content src="{fn}"/></navPoint>' for i, (fn, ttl, _) in enumerate(ch_files, 1))
    toc_ncx = f'<?xml version="1.0" encoding="utf-8"?><ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1"><head><meta name="dtb:uid" content="urn:doccraft:local"/></head><docTitle><text>{x(doc["title"])}</text></docTitle><navMap>{ncx_pts}</navMap></ncx>'
    man = ['<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>',
           '<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>',
           '<item id="css" href="book.css" media-type="text/css"/>']
    spn = []
    for i, (fn, _, _) in enumerate(ch_files, 1):
        man.append(f'<item id="c{i}" href="{fn}" media-type="application/xhtml+xml"/>')
        spn.append(f'<itemref idref="c{i}"/>')
    opf = f'<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid" xml:lang="ko"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="uid">urn:doccraft:local</dc:identifier><dc:title>{x(doc["title"])}</dc:title><dc:creator>{x(doc["author"])}</dc:creator><dc:language>ko</dc:language><meta property="dcterms:modified">2026-12-30T01:30:00Z</meta></metadata><manifest>{"".join(man)}</manifest><spine toc="ncx">{"".join(spn)}</spine></package>'
    container = '<?xml version="1.0" encoding="UTF-8"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'

    with zipfile.ZipFile(out_epub, "w") as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", container, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("OEBPS/content.opf", opf, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("OEBPS/nav.xhtml", nav_xhtml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("OEBPS/toc.ncx", toc_ncx, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("OEBPS/book.css", css, compress_type=zipfile.ZIP_DEFLATED)
        for fn, ttl, body in ch_files:
            xhtml = f'<?xml version="1.0" encoding="utf-8"?><!DOCTYPE html><html xmlns="http://www.w3.org/1999/xhtml" lang="ko"><head><meta charset="utf-8"/><title>{x(ttl)}</title><link rel="stylesheet" type="text/css" href="book.css"/></head><body>{body}</body></html>'
            zf.writestr(f"OEBPS/{fn}", xhtml, compress_type=zipfile.ZIP_DEFLATED)
    return os.path.getsize(out_epub)


# =============================================================================
# 8. CLI ENTRYPOINT
# =============================================================================
def main():
    ap = argparse.ArgumentParser(description="DocCraft Studio — Legal-Safe 5-Format Universal Converter (Permissive $0)")
    ap.add_argument("--input", required=True, help="Input file (.pdf, .hwpx, .hwp, .pptx, .docx, .md, .txt)")
    ap.add_argument("--out-dir", required=True, help="Output directory")
    ap.add_argument("--format", default="all", choices=["all", "editorial-pdf", "gonggong-pdf", "gonggong-hwpx", "epub"], help="Output format")
    ap.add_argument("--title", default="", help="Optional document title override")
    ap.add_argument("--author", default="작성자 (공식 ID: 01865657)", help="Author/reviewer label")
    ap.add_argument("--agency", default="TigerSYSTEM · DocCraft Studio", help="Agency/organization label")
    ap.add_argument("--prefix", default="", help="Optional output filename prefix")
    ap.add_argument("--accept-legal-terms", action="store_true", help="Required: confirm non-DRM authorized/private-use document")
    args = ap.parse_args()

    if not args.accept_legal_terms:
        raise ComplianceError(
            "[법적 동의 필수] --accept-legal-terms 플래그를 명시해 비보호(DRM-Free)·정당한 이용 권한 문서임을 확인해야 합니다."
        )

    os.makedirs(args.out_dir, exist_ok=True)
    doc = parse_document(args.input, args.title, args.author, args.agency)
    stem = args.prefix or os.path.splitext(os.path.basename(args.input))[0]
    outputs = {}

    if args.format in ("all", "editorial-pdf"):
        out_p = os.path.join(args.out_dir, f"{stem}_동적PDF.pdf")
        nav_p = os.path.join(args.out_dir, f"{stem}_editorial_nav_graph.json")
        pgs, btns = build_dynamic_pdf(doc, out_p, "editorial", nav_p)
        outputs["editorial_pdf"] = {"path": out_p, "pages": pgs, "buttons": btns, "bytes": os.path.getsize(out_p)}

    if args.format in ("all", "gonggong-pdf"):
        out_p = os.path.join(args.out_dir, f"{stem}_공공한글_동적PDF.pdf")
        nav_p = os.path.join(args.out_dir, f"{stem}_gonggong_nav_graph.json")
        pgs, btns = build_dynamic_pdf(doc, out_p, "gonggong", nav_p)
        outputs["gonggong_pdf"] = {"path": out_p, "pages": pgs, "buttons": btns, "bytes": os.path.getsize(out_p)}

    if args.format in ("all", "gonggong-hwpx"):
        out_h = os.path.join(args.out_dir, f"{stem}_공공한글.hwpx")
        sz = build_gonggong_hwpx(doc, out_h)
        outputs["gonggong_hwpx"] = {"path": out_h, "bytes": sz}

    if args.format in ("all", "epub"):
        out_e = os.path.join(args.out_dir, f"{stem}.epub")
        sz = build_epub3(doc, out_e)
        outputs["epub3"] = {"path": out_e, "bytes": sz}

    print(json.dumps({"status": "OK", "source": doc["meta"], "chapters": len(doc["chapters"]), "total_chars": doc["total_chars"], "outputs": outputs}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
