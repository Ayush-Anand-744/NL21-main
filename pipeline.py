"""
pipeline.py — Config-driven NL-21 Related Party Transactions extraction pipeline.

Usage:
  python3 pipeline.py                          # incremental (default)
  python3 pipeline.py --force                  # re-extract everything
  python3 pipeline.py --force-company bgil sbi
  python3 pipeline.py --quarter Q1 Q3          # override config quarters
  python3 pipeline.py --dry-run                # show what would run, don't extract
  python3 pipeline.py --skip-consolidated      # ignore consolidated PDFs this run
"""

import argparse
import hashlib
import io
import json
import logging
import os
import sys
import yaml
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF — required for page-slicing in consolidated mode

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import nl21_extractor as _nl21

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-5s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extraction_config.yaml")

QUARTER_INFO = "Upto the Quarter"
YEAR_INFO    = "Current Year"


# ── Utility functions (log, slice, count) ────────────────────────────────────

def _load_processed_log(log_path: str) -> dict:
    """Load the incremental-processing log from disk (returns {} if missing)."""
    if not log_path or not os.path.exists(log_path):
        return {}
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_processed_log(log_path: str, log: dict) -> None:
    """Persist the processing log to disk."""
    try:
        Path(log_path).parent.mkdir(parents=True, exist_ok=True)
        with open(log_path, "w", encoding="utf-8") as f:
            json.dump(log, f, indent=2, default=str)
    except Exception as e:
        logger.warning(f"Could not save processed log: {e}")


def _count_vals(data: dict) -> int:
    """Count number of extracted records (Part-A rows + Part-B rows)."""
    if not data:
        return 0
    return len(data.get("part_a", [])) + len(data.get("part_b", []))


def _slice_pdf_bytes(pdf_bytes: bytes, start_page: int, end_page: int) -> bytes:
    """Extract a page range from a PDF (0-indexed, inclusive) using PyMuPDF."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    new_doc = fitz.open()
    end = min(end_page, len(doc) - 1)
    new_doc.insert_pdf(doc, from_page=start_page, to_page=end)
    buf = new_doc.tobytes()
    new_doc.close()
    doc.close()
    return buf


def _find_nl21_section_pages(
    pdf_bytes: bytes,
    keywords: List[str],
    min_matches: int = 4,
) -> Optional[Tuple[int, int]]:
    """
    Scan pages looking for the NL-21 section using keyword detection.
    Returns (start_page, end_page) as 0-indexed integers, or None if not found.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    n_pages = len(doc)
    start_page = None
    kws_lower = [k.lower() for k in keywords]

    for i in range(n_pages):
        text = doc[i].get_text().lower()
        hits = sum(1 for kw in kws_lower if kw in text)
        if hits >= min_matches:
            start_page = i
            break

    doc.close()
    if start_page is None:
        return None

    # NL-21 typically spans 1–3 pages; include up to 3 pages after start.
    end_page = min(start_page + 2, n_pages - 1)
    return start_page, end_page


def _results_from_log(
    log: dict,
    quarter: str,
    year: int,
    quarter_info: str,
    year_info: str,
) -> List[dict]:
    """
    Reconstruct result objects from the processed log so that previously
    extracted companies are included when writing the master workbook.
    """
    results = []
    for company_key, entry in log.items():
        if entry.get("status") not in ("success", "partial"):
            continue
        if entry.get("quarter") != quarter or entry.get("year") != year:
            continue
        meta = {
            "name":     entry.get("company_name", "UNKNOWN"),
            "code":     entry.get("company_code", "??-UNKNOWN"),
            "sector":   entry.get("sector", "Unknown"),
            "industry": entry.get("industry_competitors", "Unknown"),
            "gi_type":  entry.get("gi_companies_type", "Unknown"),
        }
        results.append({
            "company_key":  company_key,
            "company_meta": meta,
            "quarter":      quarter,
            "year":         year,
            "year_info":    year_info,
            "pdf_path":     entry.get("filename", ""),
            "data":         entry.get("data", {}),
        })
    return results


@dataclass
class ScanResult:
    pdf_path: str
    fname: str
    company_key: str
    quarter: str
    fiscal_year: str
    year: int
    source_type: str  # "direct" or "consolidated"
    file_hash: str


def _file_hash(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _resolve_quarters(quarters_config) -> List[str]:
    if quarters_config in ("all", ["all"]):
        return ["Q1", "Q2", "Q3", "Q4"]
    if isinstance(quarters_config, list):
        return [str(q).strip() for q in quarters_config]
    return ["Q1", "Q2", "Q3", "Q4"]


def scan(config: Dict[str, Any]) -> Tuple[List[ScanResult], List[str], List[str]]:
    base_path = config.get("base_path", "").strip()
    fiscal_years = config.get("fiscal_years", [])
    quarters = _resolve_quarters(config.get("quarters", "all"))

    if not base_path:
        raise ValueError("base_path is not set in extraction_config.yaml")
    if not os.path.exists(base_path):
        raise FileNotFoundError(f"base_path does not exist: {base_path}")

    results: List[ScanResult] = []
    unrecognized: List[str] = []
    redundant: List[str] = []

    for fy in fiscal_years:
        fy_path = os.path.join(base_path, str(fy))
        if not os.path.isdir(fy_path):
            logger.warning(f"Fiscal year folder not found, skipping: {fy_path}")
            continue

        try:
            year = int(str(fy).replace("FY", ""))
        except ValueError:
            year = 2025

        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue

            direct_companies: set = set()

            # --- Scan NL21/ subfolder (individual files) ---
            direct_path = os.path.join(q_path, "NL21")
            if os.path.isdir(direct_path):
                for fname in sorted(os.listdir(direct_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl21.detect_company_from_filename(fname)
                    if company_key:
                        pdf_path = os.path.abspath(os.path.join(direct_path, fname))
                        results.append(ScanResult(
                            pdf_path=pdf_path,
                            fname=fname,
                            company_key=company_key,
                            quarter=quarter,
                            fiscal_year=str(fy),
                            year=year,
                            source_type="direct",
                            file_hash=_file_hash(pdf_path),
                        ))
                        direct_companies.add(company_key)
                    else:
                        unrecognized.append(
                            os.path.abspath(os.path.join(direct_path, fname))
                        )

            # --- Scan Consolidated/ subfolder ---
            consol_path = os.path.join(q_path, "Consolidated")
            if config.get("consolidated_mode", "dynamic") != "skip" and os.path.isdir(consol_path):
                for fname in sorted(os.listdir(consol_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl21.detect_company_from_filename(fname)
                    if company_key is None:
                        unrecognized.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    if company_key in direct_companies:
                        redundant.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    pdf_path = os.path.abspath(os.path.join(consol_path, fname))
                    results.append(ScanResult(
                        pdf_path=pdf_path,
                        fname=fname,
                        company_key=company_key,
                        quarter=quarter,
                        fiscal_year=str(fy),
                        year=year,
                        source_type="consolidated",
                        file_hash=_file_hash(pdf_path),
                    ))

    logger.info(
        f"Scan complete: {len(results)} detected, "
        f"{len(unrecognized)} unrecognized, {len(redundant)} redundant"
    )
    return results, unrecognized, redundant


def filter_unprocessed(
    scan_results: List[ScanResult],
    log: dict,
    force: bool = False,
    force_company: Optional[List[str]] = None,
) -> List[ScanResult]:
    if force:
        return list(scan_results)

    out = []
    for r in scan_results:
        if force_company:
            if r.company_key in force_company:
                out.append(r)
            continue
        entry = log.get(r.company_key)
        already_done = (
            entry and
            entry.get("status") in ("success", "partial") and
            entry.get("quarter") == r.quarter and
            entry.get("year") == r.year
        )
        if not already_done:
            out.append(r)

    return out


def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Config file not found: {config_path}\n"
            f"Expected at: {config_path}"
        )
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def validate_config(config: dict) -> None:
    if not config.get("base_path", "").strip():
        raise ValueError(
            "base_path is not set in extraction_config.yaml\n"
            "Set it to the folder containing your FY* subfolders."
        )
    if not config.get("master_sheet_path", "").strip():
        raise ValueError(
            "master_sheet_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the output Excel file."
        )
    if not config.get("processed_log_path", "").strip():
        raise ValueError(
            "processed_log_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the processed log JSON file."
        )


def main():
    parser = argparse.ArgumentParser(description="NL-21 Config-Driven Extraction Pipeline")
    parser.add_argument("--force", action="store_true",
                        help="Re-extract all files regardless of processed log")
    parser.add_argument("--force-company", nargs="+", default=None,
                        help="Re-extract only these company keys across all quarters")
    parser.add_argument("--quarter", nargs="+", default=None,
                        help="Override config quarters e.g. --quarter Q1 Q3")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would be extracted without running")
    parser.add_argument("--skip-consolidated", action="store_true",
                        help="Ignore consolidated PDFs this run")
    parser.add_argument("--config", type=str, default=CONFIG_PATH,
                        help="Path to config file (default: extraction_config.yaml)")
    args = parser.parse_args()

    # --- Load and validate config ---
    try:
        config = load_config(args.config)
        print(f"DEBUG: Using config from {args.config}")
        print(f"DEBUG: base_path is {config.get('base_path')}")
        validate_config(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # Apply CLI overrides
    if args.quarter:
        config["quarters"] = args.quarter
    if args.skip_consolidated:
        config["consolidated_mode"] = "skip"

    if args.force_company:
        args.force_company = [_nl21._canonical_company_key(k) for k in args.force_company
                              if _nl21._canonical_company_key(k)]

    # --- Scan for PDFs ---
    logger.info("Scanning folder structure...")
    try:
        scan_results, unrecognized, redundant = scan(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    if not scan_results:
        logger.info("No PDFs found matching the config. Check base_path and fiscal_years.")
        sys.exit(0)

    # --- Filter to unprocessed ---
    log_path = config["processed_log_path"]
    log = _load_processed_log(log_path)
    to_process = filter_unprocessed(
        scan_results, log,
        force=args.force,
        force_company=args.force_company,
    )

    if not to_process:
        logger.info("All files are up-to-date. Nothing to extract.")
        logger.info("Use --force to re-extract everything.")
        sys.exit(0)

    # --- Dry run ---
    if args.dry_run:
        ind_map = defaultdict(set)
        con_map = defaultdict(set)

        for r in to_process:
            meta = _nl21.get_company_meta(r.company_key)
            display_name = (meta.get("name") or r.company_key.replace("_", " ").title())
            if r.source_type == "direct":
                ind_map[display_name].add(r.quarter)
            else:
                con_map[display_name].add(r.quarter)

        print("\n" + "=" * 60)
        print("DRY RUN — Summary of files to be processed:")
        print("=" * 60)

        print(f"\nINDIVIDUAL ({len(ind_map)} companies):")
        for name in sorted(ind_map.keys()):
            qs = ", ".join(sorted(list(ind_map[name])))
            print(f"  - {name:25s} ({qs})")

        print(f"\nCONSOLIDATED ({len(con_map)} companies):")
        for name in sorted(con_map.keys()):
            qs = ", ".join(sorted(list(con_map[name])))
            print(f"  - {name:25s} ({qs})")

        if unrecognized:
            print(f"\nUNDETECTED FILES ({len(unrecognized)}):")
            for path in sorted(unrecognized):
                print(f"  [!] {os.path.basename(path)}  ({path})")

        if redundant:
            print(f"\nREDUNDANT CONSOLIDATED FILES (SKIPPED) ({len(redundant)}):")
            for path in sorted(redundant):
                print(f"  [-] {os.path.basename(path)}  (Direct file already exists)")

        print("\n" + "=" * 60)
        sys.exit(0)

    # --- Extract ---
    master_path = config["master_sheet_path"]
    nl21_kws = config.get("nl21_keywords", [
        "NL-21", "NL21", "RELATED PARTY TRANSACTIONS",
        "PART A", "PART B", "OUTSTANDING BALANCES",
        "DESCRIPTION OF TRANSACTIONS",
    ])
    nl21_min = int(config.get("nl21_keyword_min_matches", 4))
    nl21_overrides = config.get("nl21_page_overrides") or {}
    consol_mode = config.get("consolidated_mode", "dynamic")

    succeeded = 0
    failed = 0
    failed_files = []
    new_results = []

    for result in to_process:
        logger.info(
            f"Extracting [{result.source_type}] {result.company_key} "
            f"{result.fiscal_year} {result.quarter}"
        )

        try:
            with open(result.pdf_path, "rb") as f:
                pdf_bytes = f.read()

            pdf_bytes_to_use = pdf_bytes

            if result.source_type == "direct":
                logger.info("  Processing full file (direct)")
            elif result.source_type == "consolidated":
                if consol_mode == "skip":
                    logger.info("  Skipped (consolidated_mode=skip)")
                    continue

                override = nl21_overrides.get(result.company_key) or {}
                if "start" in override:
                    s = int(override["start"]) - 1
                    e = int(override.get("end", override["start"])) - 1
                    pdf_bytes_to_use = _slice_pdf_bytes(pdf_bytes, s, e)
                    logger.info(f"  Using hard page override: pages {s+1} to {e+1}")
                else:
                    min_m = int(override.get("min_matches", nl21_min))
                    section_range = _find_nl21_section_pages(pdf_bytes, nl21_kws, min_m)
                    if section_range:
                        pdf_bytes_to_use = _slice_pdf_bytes(pdf_bytes, *section_range)
                        logger.info(f"  Detected NL-21 section: pages {section_range[0]+1} to {section_range[1]+1}")
                    else:
                        logger.warning(
                            f"  Could not find NL-21 section in consolidated PDF, "
                            f"using full file: {result.pdf_path}"
                        )

            # Infer quarter/year from ScanResult
            data = _nl21.extract_nl21_from_pdf(
                pdf_bytes_to_use,
                quarter=result.quarter,
                year=result.year,
            )
            filled = _count_vals(data) if data else 0
            status = "success" if filled >= 2 else "partial" if filled > 0 else "failed"

            meta = _nl21.get_company_meta(result.company_key)
            extraction = {
                "company_key":          result.company_key,
                "company_meta":         meta,
                "quarter":              result.quarter,
                "year":                 result.year,
                "year_info":            YEAR_INFO,
                "pdf_path":             result.pdf_path,
                "data":                 data or {},
            }
            new_results.append(extraction)

            log[result.company_key] = {
                "filename":             result.fname,
                "status":               status,
                "extracted_at":         datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "records_extracted":    filled,
                "source_type":          "consolidated_slice" if result.source_type == "consolidated" else "individual",
                "quarter":              result.quarter,
                "quarter_info":         QUARTER_INFO,
                "year":                 result.year,
                "year_info":            YEAR_INFO,
                "company_name":         meta.get("name"),
                "company_code":         meta.get("code"),
                "sector":               meta.get("sector"),
                "industry_competitors": meta.get("industry"),
                "gi_companies_type":    meta.get("gi_type"),
                "data":                 data or {},
            }
            _save_processed_log(log_path, log)

            succeeded += 1
            logger.info(f"  Done: {result.company_key} ({filled} records, {status})")

        except Exception as e:
            logger.error(f"  Failed: {result.company_key} — {e}", exc_info=True)
            failed += 1
            failed_files.append((result.pdf_path, str(e)))

    # --- Write output workbook ---
    if new_results:
        Path(master_path).parent.mkdir(parents=True, exist_ok=True)
        last = to_process[-1]

        # Merge previously extracted results from log with freshly extracted ones
        all_results = _results_from_log(
            log, last.quarter, last.year, QUARTER_INFO, YEAR_INFO
        )
        fresh_keys = {r["company_key"] for r in new_results}
        all_results = [r for r in all_results if r["company_key"] not in fresh_keys]
        all_results.extend(new_results)

        stats = {
            "files_processed": succeeded + failed,
            "files_succeeded": succeeded,
            "files_failed":    failed,
            "companies_consolidated": len(all_results),
        }

        logger.info(f"Writing master workbook to {master_path}")
        try:
            buf = _nl21.build_consolidated_nl21_excel(
                all_results,
                quarter=last.quarter,
                year=last.year,
                year_info=YEAR_INFO,
            )
            with open(master_path, "wb") as f:
                f.write(buf.getvalue())

            # Append validation sheets
            issues = _nl21.run_nl21_validations(all_results)
            _nl21.append_validation_sheets(master_path, issues, stats=stats)

            logger.info(f"Saved: {master_path}")
        except Exception as e:
            logger.error(f"Failed to write master workbook: {e}", exc_info=True)

    # --- Summary ---
    logger.info("=" * 60)
    logger.info("Pipeline complete.")
    logger.info(f"  Succeeded: {succeeded}")
    logger.info(f"  Failed:    {failed}")
    if failed_files:
        logger.info("  Failed files:")
        for path, reason in failed_files:
            logger.info(f"    {path} — {reason}")


if __name__ == "__main__":
    main()
