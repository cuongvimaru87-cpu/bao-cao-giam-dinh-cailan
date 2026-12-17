#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Persistent state and sequential report manager for APEX Cảng Cái Lân Telegram reports.

Sequential 3-stage workflow (NO barge figures):
  1. INITIAL (BC 01): Initial Draft Survey report (same standard as Cyberlogs BC 01).
  2. INTERMEDIATE (BC 02): Intermediate / Cutting Draft Survey report (mớn giữa).
  3. FINAL (BC KẾT THÚC): Final Draft Survey report (mớn nước kết thúc).
"""

import argparse
import copy
import json
import os
import re
import unicodedata
from datetime import datetime

CAILAN_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATE_DIR = os.path.join(CAILAN_DIR, "state")
VESSELS_STATE_PATH = os.path.join(STATE_DIR, "vessels_state.json")
LOCAL_MIRROR_VESSELS_PATH = "/Users/macbook/Antigravity/APEX/cailan_vessels_state_mirror.json"
PROCESSED_BATCHES_PATH = os.path.join(STATE_DIR, "processed_batches.json")
REPORTS_DIR = os.path.join(CAILAN_DIR, "reports")


def _atomic_write_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp_path = f"{path}.tmp.{os.getpid()}"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)


def _read_json(path, default):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return copy.deepcopy(default)


def normalize_vessel_name(name):
    """Strip common vessel prefixes (M/V, M.V, TAU) and return canonical uppercase display name."""
    if not name:
        return ""
    s = str(name).strip()
    s = re.sub(r"^(?:M\s*[./]?\s*V\.?|MV|TÀU|TAU)\s+", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s).strip()
    return s.upper()


def make_vessel_slug(name):
    """Convert vessel name to ASCII-safe uppercase directory/filename slug."""
    canon = normalize_vessel_name(name)
    if not canon:
        return "UNKNOWN_VESSEL"
    nfkd = unicodedata.normalize("NFKD", canon)
    ascii_str = "".join(c for c in nfkd if not unicodedata.combining(c))
    ascii_str = ascii_str.replace("Đ", "D").replace("đ", "d")
    slug = re.sub(r"[^A-Za-z0-9]+", "_", ascii_str).strip("_")
    return slug or "UNKNOWN_VESSEL"


def load_all_vessels():
    return _read_json(VESSELS_STATE_PATH, {"vessels": {}, "archived_voyages": [], "active_order": []})


def save_all_vessels(db):
    _atomic_write_json(VESSELS_STATE_PATH, db)
    if VESSELS_STATE_PATH.startswith(CAILAN_DIR):
        try:
            _atomic_write_json(LOCAL_MIRROR_VESSELS_PATH, db)
        except Exception:
            pass


def load_processed_batches():
    return _read_json(PROCESSED_BATCHES_PATH, {"processed_batches": []})


def save_processed_batches(db):
    _atomic_write_json(PROCESSED_BATCHES_PATH, db)


def get_vessel_record(vessel_name):
    db = load_all_vessels()
    slug = make_vessel_slug(vessel_name)
    return db.get("vessels", {}).get(slug)


def list_active_vessels():
    db = load_all_vessels()
    result = []
    for slug in reversed(db.get("active_order", [])):
        rec = db.get("vessels", {}).get(slug)
        if rec and rec.get("status") != "COMPLETED":
            result.append({
                "vessel_slug": slug,
                "vessel_name": rec.get("vessel_name", slug),
                "last_seq": rec.get("last_seq", 0),
                "updated_at": rec.get("updated_at"),
                "report_ref": rec.get("report_ref"),
            })
    return result


def infer_stage_and_seq(vessel_name=None, explicit_seq=None, is_intermediate=False, is_final=False):
    """Determine sequential report number and stage (INITIAL, INTERMEDIATE, FINAL)."""
    rec = get_vessel_record(vessel_name) if vessel_name else None
    last_seq = rec.get("last_seq", 0) if rec else 0
    is_completed = bool(rec and rec.get("status") == "COMPLETED")

    # If previous voyage already completed and a new initial report arrives, restart from 1
    if is_completed and not is_final and not is_intermediate and (explicit_seq is None or explicit_seq == 1):
        last_seq = 0

    if is_final:
        if explicit_seq is not None:
            seq = int(explicit_seq)
        elif is_completed and last_seq >= 1:
            seq = last_seq
        else:
            seq = last_seq + 1 if last_seq >= 1 else 1
        stage = "FINAL"
    elif is_intermediate:
        if explicit_seq is not None:
            seq = int(explicit_seq)
        elif last_seq <= 1:
            seq = 2
        else:
            seq = last_seq + 1
        stage = "INTERMEDIATE"
    else:
        if explicit_seq is not None:
            seq = int(explicit_seq)
        else:
            seq = last_seq + 1 if last_seq >= 1 else 1

        if seq == 1:
            stage = "INITIAL"
        elif seq == 2:
            stage = "INTERMEDIATE"
        else:
            stage = "FINAL"

    return {
        "vessel_name": normalize_vessel_name(vessel_name) if vessel_name else None,
        "vessel_slug": make_vessel_slug(vessel_name) if vessel_name else None,
        "existing_vessel_found": rec is not None,
        "existing_status": rec.get("status") if rec else None,
        "previous_seq": last_seq,
        "next_seq": seq,
        "stage": stage,
        "report_ref": rec.get("report_ref") if (rec and last_seq > 0) else None,
    }


def _merge_non_empty_dict(base, incoming):
    out = copy.deepcopy(base) if isinstance(base, dict) else {}
    if not isinstance(incoming, dict):
        return out
    for k, v in incoming.items():
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        if isinstance(v, dict):
            out[k] = _merge_non_empty_dict(out.get(k, {}), v)
        elif isinstance(v, list):
            if len(v) > 0:
                out[k] = copy.deepcopy(v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def merge_and_save_vessel_state(payload, output_file="", batch_dir=""):
    """Merge incoming stage payload into persistent vessel state and return full merged report payload."""
    vessel_raw = payload.get("vessel_name") or payload.get("particulars", {}).get("vessel_name")
    if not vessel_raw:
        raise ValueError("Missing vessel_name in payload")

    canon_name = normalize_vessel_name(vessel_raw)
    slug = make_vessel_slug(canon_name)
    db = load_all_vessels()
    vessels = db.setdefault("vessels", {})
    existing = vessels.get(slug)

    stage = payload.get("stage", "INITIAL").upper()
    seq = int(payload.get("report_seq", 1))

    # Archive finished voyage if starting fresh BC 01
    if existing and existing.get("status") == "COMPLETED" and stage == "INITIAL" and seq == 1:
        db.setdefault("archived_voyages", []).append(copy.deepcopy(existing))
        existing = None

    if existing is None:
        existing = {
            "vessel_name": canon_name,
            "vessel_slug": slug,
            "report_ref": payload.get("report_ref", ""),
            "status": "ACTIVE",
            "last_seq": 0,
            "created_at": datetime.now().isoformat(),
            "updated_at": datetime.now().isoformat(),
            "cargo_name": "",
            "bl_quantity": "",
            "bl_quantity_num": 0.0,
            "place_of_survey": "",
            "particulars": {},
            "cargo_info": {},
            "discharge_intro": "",
            "discharge_plan": [],
            "initial_survey": {},
            "intermediate_survey": {"has_data": False},
            "final_survey": {"has_data": False},
            "reports_history": [],
        }

    # Update top-level metadata with non-empty values
    for field in ["report_ref", "cargo_name", "bl_quantity", "place_of_survey", "discharge_intro"]:
        val = payload.get(field)
        if val and str(val).strip():
            existing[field] = val
    if payload.get("bl_quantity_num"):
        existing["bl_quantity_num"] = float(payload["bl_quantity_num"])

    existing["particulars"] = _merge_non_empty_dict(existing.get("particulars", {}), payload.get("particulars", {}))
    existing["cargo_info"] = _merge_non_empty_dict(existing.get("cargo_info", {}), payload.get("cargo_info", {}))
    if payload.get("discharge_plan"):
        existing["discharge_plan"] = copy.deepcopy(payload["discharge_plan"])

    # 1. Initial survey is populated on INITIAL (or if never populated yet), then preserved forever
    if payload.get("initial_survey"):
        if stage == "INITIAL" or not existing.get("initial_survey"):
            existing["initial_survey"] = _merge_non_empty_dict(existing.get("initial_survey", {}), payload["initial_survey"])

    # 2. Intermediate/Cutting survey (BC 02 - Mớn giữa) is populated on INTERMEDIATE and preserved for FINAL
    if payload.get("intermediate_survey"):
        inter = payload["intermediate_survey"]
        if (
            stage == "INTERMEDIATE"
            or inter.get("has_data")
            or inter.get("parties_results")
            or inter.get("discharged_at_anchorage_tons")
            or inter.get("survey_time")
        ):
            merged_inter = _merge_non_empty_dict(existing.get("intermediate_survey", {}), inter)
            merged_inter["has_data"] = True
            existing["intermediate_survey"] = merged_inter

    # 3. Final survey (Mớn nước kết thúc) is populated on FINAL stage (NO barge data)
    if payload.get("final_survey"):
        fin_in = copy.deepcopy(payload["final_survey"])
        fin_in.pop("final_barge_summary", None)
        fin = _merge_non_empty_dict(existing.get("final_survey", {}), fin_in)
        if stage == "FINAL" or fin.get("parties_results") or fin.get("total_discharged_vessel_tons"):
            fin["has_data"] = True
        existing["final_survey"] = fin

    existing["last_seq"] = max(existing.get("last_seq", 0), seq)
    existing["status"] = "COMPLETED" if stage == "FINAL" else "ACTIVE"
    existing["updated_at"] = datetime.now().isoformat()

    out_docx = output_file or payload.get("output_file", "")
    pdf_file = payload.get("pdf_file") or (
        os.path.splitext(out_docx)[0] + ".pdf" if out_docx.lower().endswith(".docx") else ""
    )
    history_entry = {
        "seq": seq,
        "stage": stage,
        "report_no": payload.get("report_no", ""),
        "date_str": payload.get("date_str", ""),
        "output_file": out_docx,
        "pdf_file": pdf_file,
        "batch_dir": batch_dir or payload.get("batch_dir", ""),
        "created_at": datetime.now().isoformat(),
    }
    hist = [h for h in existing.get("reports_history", []) if h.get("seq") != seq]
    hist.append(history_entry)
    hist.sort(key=lambda x: x.get("seq", 0))
    existing["reports_history"] = hist

    vessels[slug] = existing
    active_order = [s for s in db.get("active_order", []) if s != slug]
    active_order.append(slug)
    db["active_order"] = active_order
    save_all_vessels(db)

    merged = copy.deepcopy(existing)
    merged["stage"] = stage
    merged["report_seq"] = seq
    merged["report_no"] = payload.get("report_no", "")
    merged["date_str"] = payload.get("date_str", "")
    merged["report_title"] = payload.get("report_title", "")
    merged["report_subtitle"] = payload.get("report_subtitle", "")
    merged["signer_title"] = payload.get("signer_title", "Giám định viên")
    merged["signer_name"] = payload.get("signer_name", "Đào Quang Trung")
    merged["signer_phone"] = payload.get("signer_phone", "")
    merged["appendix_images"] = payload.get("appendix_images", [])
    return merged


def get_report_output_path(vessel_name, seq, stage):
    slug = make_vessel_slug(vessel_name)
    vdir = os.path.join(REPORTS_DIR, slug)
    os.makedirs(vdir, exist_ok=True)
    fname = f"Báo cáo_{seq:02d}_{slug}.docx"
    return os.path.join(vdir, fname)


def main():
    parser = argparse.ArgumentParser(description="Manage APEX Cảng Cái Lân sequential vessel state")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list-active")

    p_next = sub.add_parser("next-report")
    p_next.add_argument("--vessel", required=False, default="")
    p_next.add_argument("--explicit-seq", type=int, default=None)
    p_next.add_argument("--is-intermediate", action="store_true")
    p_next.add_argument("--is-final", action="store_true")

    p_load = sub.add_parser("load")
    p_load.add_argument("--vessel", required=True)

    p_save = sub.add_parser("save")
    p_save.add_argument("--json", required=True)
    p_save.add_argument("--output-file", default="")
    p_save.add_argument("--batch-dir", default="")
    p_save.add_argument("--out-merged", default="")

    args = parser.parse_args()
    if args.cmd == "list-active":
        print(json.dumps(list_active_vessels(), ensure_ascii=False, indent=2))
    elif args.cmd == "next-report":
        res = infer_stage_and_seq(
            args.vessel or None,
            args.explicit_seq,
            is_intermediate=args.is_intermediate,
            is_final=args.is_final,
        )
        res["active_vessels"] = list_active_vessels()
        print(json.dumps(res, ensure_ascii=False, indent=2))
    elif args.cmd == "load":
        rec = get_vessel_record(args.vessel)
        print(json.dumps(rec or {}, ensure_ascii=False, indent=2))
    elif args.cmd == "save":
        with open(args.json, "r", encoding="utf-8") as f:
            payload = json.load(f)
        merged = merge_and_save_vessel_state(payload, args.output_file, args.batch_dir)
        if args.out_merged:
            _atomic_write_json(args.out_merged, merged)
        print(json.dumps({
            "ok": True,
            "vessel_slug": merged["vessel_slug"],
            "report_seq": merged["report_seq"],
            "stage": merged["stage"],
        }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
