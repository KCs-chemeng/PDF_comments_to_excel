#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
PDF 주석(Annotation) 추출 → Excel(xlsx) 저장 스크립트
 - 입력: PDF 파일/폴더/글롭 (여러 개)
 - 출력: xlsx (기본: ./pdf_comments.xlsx)
 - 옵션:
    --recursive : 폴더 입력 시 하위폴더까지
    --types     : 포함할 주석 타입을 쉼표로 (예: Text,FreeText,Highlight)
    --out       : 출력 xlsx 경로
    --by-file   : 파일별로 시트를 분리해서 저장 (기본은 하나의 시트에 병합)
 - 컬럼:
    No, Doc.No, Doc.Title, Page, Type, Author, Subject,
    Comment, Modified, Created, ColorRGB, Rect, FilePath
"""

import argparse
import os
import re
from pathlib import Path
from typing import List, Optional, Dict

import fitz  # PyMuPDF
import pandas as pd


def expand_inputs(inputs: List[str], recursive: bool = False) -> List[Path]:
    files: List[Path] = []
    for inp in inputs:
        p = Path(inp)
        if p.is_file() and p.suffix.lower() == ".pdf":
            files.append(p)
            continue
        if p.is_dir():
            pattern = "**/*.pdf" if recursive else "*.pdf"
            files.extend(sorted(p.glob(pattern)))
            continue
        # 글롭 표현
        files.extend(sorted(Path().glob(inp)))
    files = [f for f in files if f.is_file() and f.suffix.lower() == ".pdf"]
    # 중복 제거
    seen, uniq = set(), []
    for f in files:
        r = str(f.resolve())
        if r not in seen:
            seen.add(r)
            uniq.append(Path(r))
    return uniq


def guess_title(page_text: str, meta_title: Optional[str], fallback: str) -> str:
    lines = [ln.strip() for ln in page_text.splitlines() if ln.strip()]
    # 1) "NN.NN TITLE" 같은 라인
    for ln in lines[:40]:
        if re.match(r"^\d{1,2}\.\d{1,2}\s+.+", ln):
            return ln
    # 2) 대문자 헤더 추정
    for ln in lines[:40]:
        if ln.isupper() and 4 <= len(ln) <= 100 and "DOC" not in ln and "REV" not in ln:
            return ln
    # 3) 메타데이터 title → 파일명
    return (meta_title or "").strip() or fallback


def color_to_rgb_str(annot) -> str:
    try:
        col = annot.colors  # {'stroke': (r,g,b), 'fill': (r,g,b)} in 0..1
        for key in ("stroke", "fill"):
            if key in col and col[key]:
                r, g, b = col[key]
                return f"{int(r*255)},{int(g*255)},{int(b*255)}"
    except Exception:
        pass
    return ""


def iter_annots(page):
    # PyMuPDF 버전차 안전 접근
    try:
        a = page.first_annot
        while a:
            yield a
            a = a.next
    except Exception:
        try:
            for a in page.annots():
                yield a
        except Exception:
            return


COLUMNS = ["No", "Doc.No", "Doc.Title", "Page", "Type",
           "Author", "Subject", "Comment", "Modified", "Created",
           "ColorRGB", "Rect", "FilePath"]


def extract_one(pdf: Path, type_filter: Optional[List[str]]) -> pd.DataFrame:
    rows: List[Dict] = []
    try:
        doc = fitz.open(pdf)
    except Exception as e:
        print(f"[WARN] 열기 실패: {pdf} ({e})")
        return pd.DataFrame(columns=COLUMNS)

    doc_no = pdf.stem
    meta_title = doc.metadata.get("title") or None
    doc_title = guess_title(doc[0].get_text("text"), meta_title, doc_no) if doc.page_count else doc_no

    seq = 1
    for pno in range(len(doc)):
        page = doc[pno]
        for annot in iter_annots(page):
            info = annot.info or {}
            try:
                a_type = annot.type[1]  # (code, name)
            except Exception:
                a_type = (info.get("subtype") or "").strip()

            if type_filter and a_type.lower() not in type_filter:
                continue

            author = (info.get("title") or info.get("creator") or "").strip()
            subject = (info.get("subject") or "").strip()
            content = (info.get("content") or "").strip()
            if not content:
                try:
                    txt = annot.get_text("text")
                    if txt and txt.strip():
                        content = txt.strip()
                except Exception:
                    pass
            if not content and subject:
                content = subject

            modified = (info.get("modDate") or "").strip()
            created = (info.get("creationDate") or "").strip()
            color = color_to_rgb_str(annot)
            try:
                rect = ",".join(f"{v:.2f}" for v in annot.rect)
            except Exception:
                rect = ""

            rows.append({
                "No": seq,
                "Doc.No": doc_no,
                "Doc.Title": doc_title,
                "Page": pno + 1,
                "Type": a_type,
                "Author": author,
                "Subject": subject,
                "Comment": content,
                "Modified": modified,
                "FilePath": str(pdf),
            })
            seq += 1

    doc.close()
    return pd.DataFrame(rows, columns=COLUMNS)


def write_autofit_xlsx(writer: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame):
    df.to_excel(writer, index=False, sheet_name=sheet_name)
    ws = writer.sheets[sheet_name]

    # 헤더 고정
    ws.freeze_panes(1, 0)

    # 대략적 자동열너비
    max_width = 80  # 과도확대 방지
    for idx, col in enumerate(df.columns, start=1):
        series = df[col].astype(str)
        # 평균 + 최대 길이 고려 (한글은 1.6배 여유)
        width = min(max(series.map(len).max() + 2, len(col) + 2), max_width)
        width = int(width * 1.2)
        ws.set_column(idx - 1, idx - 1, width)


def main():
    ap = argparse.ArgumentParser(description="Extract PDF annotations to Excel (xlsx).")
    ap.add_argument("inputs", nargs="+", help="PDF files, folders, or globs")
    ap.add_argument("--out", default="pdf_comments.xlsx", help="Output xlsx path")
    ap.add_argument("--recursive", action="store_true", help="Recurse into subfolders when inputs include folders")
    ap.add_argument("--types", default="", help="Comma-separated annotation types (e.g., Text,FreeText,Highlight). Empty=all.")
    ap.add_argument("--by-file", action="store_true", help="Write each PDF to its own sheet instead of one merged sheet")
    args = ap.parse_args()

    type_filter = None
    if args.types.strip():
        type_filter = [t.strip().lower() for t in args.types.split(",") if t.strip()]

    pdfs = expand_inputs(args.inputs, recursive=args.recursive)
    if not pdfs:
        print("[ERROR] 입력에 맞는 PDF가 없습니다.")
        return

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        if args.by_file:
            for pdf in pdfs:
                df = extract_one(pdf, type_filter)
                sheet = pdf.stem[:31] or "Sheet"  # 엑셀 시트명 제한
                if df.empty:
                    # 최소 헤더라도 생성
                    df = pd.DataFrame(columns=COLUMNS)
                write_autofit_xlsx(writer, sheet, df)
        else:
            # 하나의 시트로 병합
            frames = []
            for pdf in pdfs:
                frames.append(extract_one(pdf, type_filter))
            merged = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=COLUMNS)
            write_autofit_xlsx(writer, "Comments", merged)

    print(f"[OK] 엑셀 저장 완료: {out_path.resolve()}")


if __name__ == "__main__":
    main()