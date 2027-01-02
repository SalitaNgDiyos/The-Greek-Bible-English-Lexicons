#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-or-later
# Copyright (C) 2027 Teofilo
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU Affero General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.

"""Standardize packaged lexicon filenames to TGBEL_YYYY-MM-DD_HHMM.dct.twm /
TGBEL_YYYY-MM-DD_HHMM.dct.zip, update Appendix – Notes on this edition
(tid=24331), verify RTF brace balance and SQLite integrity, and write CSV log."""

from __future__ import annotations

import csv
import glob
import os
import sqlite3
import tempfile
import zipfile
from pathlib import Path

OUT_TAG = "2027-01-02_1436"
OUT_TWM = f"TGBEL_{OUT_TAG}.dct.twm"
OUT_ZIP = f"TGBEL_{OUT_TAG}.dct.zip"
CSV_OUT = Path("change-logs") / f"TGBEL_rename_{OUT_TAG}.csv"
APPENDIX_TID = 24331


def rtf_escape(text: str) -> str:
    out = []
    for ch in text:
        code = ord(ch)
        if ch in ("\\", "{", "}"):
            out.append("\\" + ch)
        elif code < 128:
            out.append(ch)
        elif code < 32768:
            out.append(f"\\u{code} ")
        else:
            out.append(f"\\u{code - 65536} ")
    return "".join(out)


def brace_depth(s: str) -> int:
    depth = 0
    i = 0
    n = len(s)
    while i < n:
        if s[i] == "\\" and i + 1 < n and s[i + 1] in ("\\", "{", "}"):
            i += 2
            continue
        if s[i] == "{":
            depth += 1
        elif s[i] == "}":
            depth -= 1
        i += 1
    return depth


def find_source_zip() -> str:
    zips = sorted(glob.glob("TGBEL_*.dct.zip") + glob.glob("GBL-EPV_*.dct.zip"))
    zips = [z for z in zips if os.path.basename(z) != OUT_ZIP]
    if not zips:
        raise FileNotFoundError("No source TGBEL_*.dct.zip or GBL-EPV_*.dct.zip found")
    return zips[-1]


def main() -> None:
    src_zip = find_source_zip()
    print(f"Reading source archive: {src_zip}")

    with tempfile.TemporaryDirectory() as tmpdir:
        with zipfile.ZipFile(src_zip, "r") as zf:
            twm_names = [n for n in zf.namelist() if n.endswith(".dct.twm")]
            assert len(twm_names) == 1, f"Expected 1 .dct.twm in zip, found {twm_names}"
            extracted = zf.extract(twm_names[0], tmpdir)

        out_twm_path = os.path.join(tmpdir, OUT_TWM)
        os.rename(extracted, out_twm_path)

        conn = sqlite3.connect(out_twm_path)
        cur = conn.cursor()

        cur.execute("UPDATE config SET value = ? WHERE name = 'version.date'", (OUT_TAG[:10],))

        row = cur.execute(
            "SELECT data FROM content WHERE topic_id = ?", (APPENDIX_TID,)
        ).fetchone()
        assert row is not None, f"Appendix topic_id={APPENDIX_TID} not found"
        raw = row[0]
        is_bytes = isinstance(raw, bytes)
        orig_rtf = raw.decode("utf-8") if is_bytes else raw

        old_date_str = "revised 1 January 2027"
        new_date_str = "revised 2 January 2027"
        assert old_date_str in orig_rtf, f"Expected '{old_date_str}' in Appendix"
        updated_rtf = orig_rtf.replace(old_date_str, new_date_str, 1)

        changelog_body = (
            "standardized packaged module filenames to TGBEL_YYYY-MM-DD_HHMM.dct.twm "
            "(zipped as TGBEL_YYYY-MM-DD_HHMM.dct.zip) and cleaned up superseded releases."
        )
        new_line = (
            r"\pard\sb0\sa120\li0\fi0 {\plain\f0\fs20\b 2 January 2027: }"
            r"{\plain\f0\fs20 " + rtf_escape(changelog_body) + r"}\par"
        )

        idx = updated_rtf.rfind("}")
        assert idx != -1, "Missing closing brace in Appendix RTF"
        prefix = updated_rtf[:idx]
        if not prefix.endswith("\n"):
            prefix += "\n"
        updated_rtf = prefix + new_line + "\n" + updated_rtf[idx:]

        assert brace_depth(updated_rtf) == brace_depth(orig_rtf), (
            f"Appendix brace depth mismatch: {brace_depth(orig_rtf)} -> {brace_depth(updated_rtf)}"
        )

        stored = updated_rtf.encode("utf-8") if is_bytes else updated_rtf
        cur.execute(
            "UPDATE content SET data = ? WHERE topic_id = ?", (stored, APPENDIX_TID)
        )
        conn.commit()

        ic = cur.execute("PRAGMA integrity_check;").fetchall()
        assert ic == [("ok",)], f"SQLite integrity_check failed: {ic}"
        conn.close()
        print("Updated Appendix (tid=24331); brace_depth preserved; PRAGMA integrity_check = ok")

        with zipfile.ZipFile(OUT_ZIP, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            zf.write(out_twm_path, arcname=OUT_TWM)
        print(f"Wrote {OUT_ZIP} ({os.path.getsize(OUT_ZIP):,} bytes)")

    CSV_OUT.parent.mkdir(parents=True, exist_ok=True)
    with open(CSV_OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["topic_id", "subject", "change"])
        w.writerow([
            APPENDIX_TID,
            "Appendix – Notes on this edition",
            f"Standardized packaged filename to {OUT_TWM} / {OUT_ZIP}; updated Appendix revision date to 2 January 2027 and appended changelog entry.",
        ])
    print(f"Wrote {CSV_OUT}")


if __name__ == "__main__":
    main()
