#!/usr/bin/env python
# -*- coding: utf-8 -*-

import os
import re
import threading
import queue
from pathlib import Path
from typing import List, Optional, Dict

import fitz  # PyMuPDF
import pandas as pd

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ===================== PDF Logic =====================

COLUMNS = ["No", "Doc.No", "Doc.Title", "Page", "Type",
           "Author", "Subject", "Comment"]  # 요구에 맞춰 슬림화

DEFAULT_EXCLUDED_TYPES = ["stamp", "line", "cloud"]  # 대소문자 무시


def guess_title(page_text: str, meta_title: Optional[str], fallback: str) -> str:
    lines = [ln.strip() for ln in page_text.splitlines() if ln.strip()]
    for ln in lines[:40]:
        if re.match(r"^\d{1,2}\.\d{1,2}\s+.+", ln):
            return ln
    for ln in lines[:40]:
        if ln.isupper() and 4 <= len(ln) <= 100 and "DOC" not in ln and "REV" not in ln:
            return ln
    return (meta_title or "").strip() or fallback


def iter_annots(page):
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


def is_excluded_type(a_type: str, subject: str, excluded: List[str]) -> bool:
    t = (a_type or "").lower()
    s = (subject or "").lower()
    ex = [e.strip().lower() for e in excluded if e.strip()]
    # Cloud는 뷰어에 따라 Polygon/FreeText subject="Cloud" 등으로 들어올 수 있음.
    if "cloud" in ex and ("cloud" in t or "cloud" in s):
        return True
    if "stamp" in ex and "stamp" in t:
        return True
    if "line" in ex and ("line" in t and t != "polyline" and t != "underline"):  # 'Underline'은 유지
        return True
    return False


def expand_inputs(paths: List[Path], recursive: bool) -> List[Path]:
    out: List[Path] = []
    for p in paths:
        if p.is_file() and p.suffix.lower() == ".pdf":
            out.append(p)
        elif p.is_dir():
            pattern = "**/*.pdf" if recursive else "*.pdf"
            out += sorted(p.glob(pattern))
    # 중복 제거
    seen, uniq = set(), []
    for f in out:
        r = str(f.resolve())
        if r not in seen:
            seen.add(r)
            uniq.append(Path(r))
    return uniq


def extract_one(pdf: Path, excluded_types: List[str]) -> pd.DataFrame:
    rows: List[Dict] = []
    try:
        doc = fitz.open(pdf)
    except Exception as e:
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
                a_type = annot.type[1]
            except Exception:
                a_type = (info.get("subtype") or "").strip()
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

            if is_excluded_type(a_type, subject, excluded_types):
                continue

            if not content and subject:
                content = subject

            rows.append({
                "No": seq,
                "Doc.No": doc_no,
                "Doc.Title": doc_title,
                "Page": pno + 1,
                "Type": a_type,
                "Author": author,
                "Subject": subject,
                "Comment": content,
            })
            seq += 1

    doc.close()
    return pd.DataFrame(rows, columns=COLUMNS)


def write_excel(path: Path, df: pd.DataFrame, by_file_frames=None):
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        if by_file_frames:
            for sheet_name, sub_df in by_file_frames.items():
                sub_df.to_excel(writer, index=False, sheet_name=sheet_name)
                ws = writer.sheets[sheet_name]
                ws.freeze_panes(1, 0)
                _autowidth(ws, sub_df)
        else:
            df.to_excel(writer, index=False, sheet_name="Comments")
            ws = writer.sheets["Comments"]
            ws.freeze_panes(1, 0)
            _autowidth(ws, df)


def _autowidth(ws, df: pd.DataFrame):
    max_width = 80
    for idx, col in enumerate(df.columns, start=1):
        series = df[col].astype(str)
        width = min(max(series.map(len).max() + 2, len(col) + 2), max_width)
        width = int(width * 1.2)
        ws.set_column(idx - 1, idx - 1, width)

# ===================== GUI =====================

class PDFCommentsGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF Comments → Excel")
        self.geometry("820x560")
        self.minsize(820, 560)

        self.selected_paths: List[Path] = []
        self.recursive = tk.BooleanVar(value=False)
        self.by_file = tk.BooleanVar(value=False)
        self.out_path = tk.StringVar(value=str(Path.cwd() / "pdf_comments.xlsx"))
        self.excluded_types = tk.StringVar(value="stamp,line,cloud")  # 기본 제외
        self.running = False
        self.stop_event = threading.Event()
        self.log_q = queue.Queue()

        self._build_ui()

    # ---------- UI ----------
    def _build_ui(self):
        frm_top = ttk.Frame(self, padding=8)
        frm_top.pack(fill="x")

        ttk.Button(frm_top, text="파일 추가", command=self.add_files).pack(side="left", padx=2)
        ttk.Button(frm_top, text="폴더 추가", command=self.add_folder).pack(side="left", padx=2)
        ttk.Button(frm_top, text="선택 비우기", command=self.clear_list).pack(side="left", padx=2)

        ttk.Checkbutton(frm_top, text="하위폴더 포함(재귀)", variable=self.recursive).pack(side="left", padx=12)
        ttk.Checkbutton(frm_top, text="파일별 시트 분리", variable=self.by_file).pack(side="left", padx=12)

        frm_mid = ttk.Frame(self, padding=8)
        frm_mid.pack(fill="both", expand=True)

        self.listbox = tk.Listbox(frm_mid, height=10, selectmode="extended")
        self.listbox.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(frm_mid, orient="vertical", command=self.listbox.yview)
        scrollbar.pack(side="left", fill="y")
        self.listbox.config(yscrollcommand=scrollbar.set)

        frm_opts = ttk.Frame(self, padding=8)
        frm_opts.pack(fill="x")

        ttk.Label(frm_opts, text="제외할 주석 Type (쉼표로 구분, 대소문자 무시):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm_opts, textvariable=self.excluded_types).grid(row=0, column=1, sticky="we", padx=6)
        frm_opts.columnconfigure(1, weight=1)

        ttk.Label(frm_opts, text="출력 파일(xlsx):").grid(row=1, column=0, sticky="w", pady=(6,0))
        ttk.Entry(frm_opts, textvariable=self.out_path).grid(row=1, column=1, sticky="we", padx=6, pady=(6,0))
        ttk.Button(frm_opts, text="찾아보기", command=self.browse_out).grid(row=1, column=2, padx=2, pady=(6,0))

        frm_btns = ttk.Frame(self, padding=8)
        frm_btns.pack(fill="x")

        self.btn_start = ttk.Button(frm_btns, text="실행", command=self.start_run)
        self.btn_stop = ttk.Button(frm_btns, text="중단", command=self.stop_run, state="disabled")
        self.btn_start.pack(side="left", padx=2)
        self.btn_stop.pack(side="left", padx=2)

        self.progress = ttk.Progressbar(frm_btns, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, padx=10)

        frm_log = ttk.LabelFrame(self, text="로그", padding=6)
        frm_log.pack(fill="both", expand=True, padx=8, pady=(0,8))
        self.txt_log = tk.Text(frm_log, height=10)
        self.txt_log.pack(fill="both", expand=True)

        self.after(100, self._poll_log)

    # ---------- Handlers ----------
    def add_files(self):
        fpaths = filedialog.askopenfilenames(filetypes=[("PDF files", "*.pdf")])
        for f in fpaths:
            p = Path(f)
            if p not in self.selected_paths:
                self.selected_paths.append(p)
                self.listbox.insert("end", str(p))

    def add_folder(self):
        d = filedialog.askdirectory()
        if not d:
            return
        p = Path(d)
        if p not in self.selected_paths:
            self.selected_paths.append(p)
            self.listbox.insert("end", f"[DIR] {p}")

    def clear_list(self):
        self.selected_paths.clear()
        self.listbox.delete(0, "end")

    def browse_out(self):
        f = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="pdf_comments.xlsx"
        )
        if f:
            self.out_path.set(f)

    def start_run(self):
        if self.running:
            return
        if not self.selected_paths:
            messagebox.showwarning("안내", "파일 또는 폴더를 먼저 추가하세요.")
            return
        out = Path(self.out_path.get())
        out.parent.mkdir(parents=True, exist_ok=True)

        self.running = True
        self.stop_event.clear()
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.txt_log.delete("1.0", "end")
        self._log("작업 시작")

        # 대상 PDF 확장
        exp = expand_inputs(self.selected_paths, self.recursive.get())
        if not exp:
            self._log("선택에 해당하는 PDF가 없습니다.")
            self.running = False
            self.btn_start.config(state="normal")
            self.btn_stop.config(state="disabled")
            return

        self.progress.config(maximum=len(exp), value=0)

        excluded = [s.strip() for s in self.excluded_types.get().split(",") if s.strip()]
        t = threading.Thread(target=self._run_worker, args=(exp, excluded, out, self.by_file.get()), daemon=True)
        t.start()

    def stop_run(self):
        if not self.running:
            return
        self.stop_event.set()
        self._log("중단 요청됨…")

    # ---------- Worker ----------
    def _run_worker(self, pdfs: List[Path], excluded: List[str], out_path: Path, by_file: bool):
        try:
            if by_file:
                frames = {}
                for i, pdf in enumerate(pdfs, 1):
                    if self.stop_event.is_set():
                        break
                    self._log(f"[{i}/{len(pdfs)}] {pdf.name} 처리 중…")
                    df = extract_one(pdf, excluded)
                    if df.empty:
                        self._log(f"  → 주석 없음 또는 추출 실패")
                    # 시트명 31자 제한
                    sheet = pdf.stem[:31] or "Sheet"
                    frames[sheet] = df
                    self._advance_progress()
                if not frames:
                    self._log("결과가 비어 있습니다.")
                else:
                    write_excel(out_path, pd.DataFrame(columns=COLUMNS), by_file_frames=frames)
            else:
                all_frames = []
                for i, pdf in enumerate(pdfs, 1):
                    if self.stop_event.is_set():
                        break
                    self._log(f"[{i}/{len(pdfs)}] {pdf.name} 처리 중…")
                    df = extract_one(pdf, excluded)
                    all_frames.append(df)
                    self._advance_progress()
                merged = pd.concat(all_frames, ignore_index=True) if all_frames else pd.DataFrame(columns=COLUMNS)
                write_excel(out_path, merged)

            if self.stop_event.is_set():
                self._log("사용자에 의해 중단되었습니다.")
            else:
                self._log(f"완료: {out_path}")
        except Exception as e:
            self._log(f"[오류] {e}")
        finally:
            self.running = False
            self.btn_start.config(state="normal")
            self.btn_stop.config(state="disabled")

    # ---------- Utils ----------
    def _advance_progress(self):
        self.progress.step(1)

    def _log(self, msg: str):
        self.log_q.put(msg)

    def _poll_log(self):
        try:
            while True:
                msg = self.log_q.get_nowait()
                self.txt_log.insert("end", msg + "\n")
                self.txt_log.see("end")
        except queue.Empty:
            pass
        self.after(100, self._poll_log)


if __name__ == "__main__":
    app = PDFCommentsGUI()
    app.mainloop()
