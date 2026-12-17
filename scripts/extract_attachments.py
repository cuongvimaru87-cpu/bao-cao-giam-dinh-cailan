#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract text/tables from incoming batch attachments (.xlsx, .docx, .doc, .csv, .pdf, and images via macOS Vision OCR)."""

import argparse
import csv
import glob
import os
import subprocess
import tempfile
import openpyxl
import docx


SWIFT_OCR_CODE = r"""
import Foundation
import Vision
import AppKit

guard CommandLine.arguments.count > 1 else { exit(1) }
let path = CommandLine.arguments[1]
let url = URL(fileURLWithPath: path)
guard let img = NSImage(contentsOf: url),
      let tiff = img.tiffRepresentation,
      let rep = NSBitmapImageRep(data: tiff),
      let cgImg = rep.cgImage else {
    print("[ERR: Cannot open image \(path)]")
    exit(0)
}
let req = VNRecognizeTextRequest()
req.recognitionLevel = .accurate
req.usesLanguageCorrection = true
req.recognitionLanguages = ["vi-VN", "en-US"]
let handler = VNImageRequestHandler(cgImage: cgImg, options: [:])
try? handler.perform([req])
for obs in req.results ?? [] {
    if let top = obs.topCandidates(1).first {
        print(top.string)
    }
}
"""

SWIFT_PDF_CODE = r"""
import Foundation
import PDFKit

guard CommandLine.arguments.count > 1 else { exit(1) }
let url = URL(fileURLWithPath: CommandLine.arguments[1])
guard let doc = PDFDocument(url: url) else {
    print("[ERR: Cannot open PDF]")
    exit(0)
}
for i in 0..<doc.pageCount {
    if let page = doc.page(at: i) {
        print("--- PAGE \(i + 1) ---")
        print(page.string ?? "")
    }
}
"""


def dump_xlsx(path):
    print(f"\n=== XLSX: {os.path.basename(path)} ===")
    wb = openpyxl.load_workbook(path, data_only=True)
    for name in wb.sheetnames:
        ws = wb[name]
        print(f"--- Sheet: {name} (rows={ws.max_row}, cols={ws.max_column}) ---")
        for ri, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if any(v is not None and str(v).strip() != "" for v in row):
                vals = [str(v).strip() if v is not None else "" for v in row]
                while vals and vals[-1] == "":
                    vals.pop()
                print(f"R{ri}: " + " | ".join(vals))


def dump_docx(path):
    print(f"\n=== DOCX: {os.path.basename(path)} ===")
    d = docx.Document(path)
    for p in d.paragraphs:
        if p.text.strip():
            print(p.text.strip())
    for ti, t in enumerate(d.tables):
        print(f"--- Table {ti} ---")
        for ri, row in enumerate(t.rows):
            print(f"R{ri}: " + " | ".join(c.text.replace("\n", " ").strip() for c in row.cells))


def dump_doc(path):
    print(f"\n=== DOC: {os.path.basename(path)} ===")
    res = subprocess.run(["textutil", "-convert", "txt", "-stdout", path], capture_output=True, text=True)
    print(res.stdout)


def dump_csv(path):
    print(f"\n=== CSV: {os.path.basename(path)} ===")
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        reader = csv.reader(f)
        for ri, row in enumerate(reader, start=1):
            if any(x.strip() for x in row):
                print(f"R{ri}: " + " | ".join(x.strip() for x in row))


def dump_pdf(path):
    print(f"\n=== PDF: {os.path.basename(path)} ===")
    with tempfile.NamedTemporaryFile("w", suffix=".swift", delete=False) as tf:
        tf.write(SWIFT_PDF_CODE)
        sw = tf.name
    try:
        res = subprocess.run(["swift", sw, path], capture_output=True, text=True, timeout=30)
        print(res.stdout.strip())
    finally:
        os.remove(sw)


def dump_image_ocr(path):
    print(f"\n=== IMAGE OCR: {os.path.basename(path)} ===")
    with tempfile.NamedTemporaryFile("w", suffix=".swift", delete=False) as tf:
        tf.write(SWIFT_OCR_CODE)
        sw = tf.name
    try:
        res = subprocess.run(["swift", sw, path], capture_output=True, text=True, timeout=30)
        print(res.stdout.strip())
    finally:
        os.remove(sw)


def main():
    parser = argparse.ArgumentParser(description="Dump contents of all attachments in a CYBERLOGS batch directory")
    parser.add_argument("--batch-dir", required=True)
    parser.add_argument("--ocr-images", action="store_true", help="Also run macOS Vision OCR on images")
    args = parser.parse_args()

    files = sorted(glob.glob(os.path.join(args.batch_dir, "*")))
    for p in files:
        if os.path.isdir(p):
            continue
        ext = os.path.splitext(p)[1].lower()
        base = os.path.basename(p)
        if base in ("batch_meta.json",):
            continue
        if ext in (".txt",):
            print(f"\n=== TEXT: {base} ===")
            with open(p, "r", encoding="utf-8", errors="replace") as f:
                print(f.read())
        elif ext in (".xlsx", ".xlsm"):
            dump_xlsx(p)
        elif ext == ".docx":
            dump_docx(p)
        elif ext == ".doc":
            dump_doc(p)
        elif ext == ".csv":
            dump_csv(p)
        elif ext == ".pdf":
            dump_pdf(p)
        elif ext in (".jpg", ".jpeg", ".png", ".webp", ".heic") and args.ocr_images:
            dump_image_ocr(p)


if __name__ == "__main__":
    main()
