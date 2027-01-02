#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-or-later
# Copyright (C) 2027 Bro. Ed
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU Affero General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.

"""Standardize personal attribution fields inside TGBEL (config.contributors,
config.publisher, config.about, and Appendix tid=24331) to 'Bro. Ed' and
append a changelog entry to Appendix – Notes on this edition."""

from __future__ import annotations

import csv
import glob
import os
import re
import sqlite3
import tempfile
import zipfile
from pathlib import Path

OUT_TAG = "2027-01-02_1912"
OUT_TWM = f"TGBEL_{OUT_TAG}.dct.twm"
OUT_ZIP = f"TGBEL_{OUT_TAG}.dct.zip"
CSV_OUT = Path("change-logs") / f"TGBEL_attribution_{OUT_TAG}.csv"
APPENDIX_TID = 24331
TARGET_NAME = "Bro. Ed"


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
    zips = sorted(glob.glob("TGBEL_*.dct.zip"))
    zips = [z for z in zips if os.path.basename(z) != OUT_ZIP]
    if not zips:
        raise FileNotFoundError("No source TGBEL_*.dct.zip found")
    return zips[-1]


def main() -> None:
    src_zip = find_source_zip()
    print(f"Reading source archive: {src_zip}")
    changes: list[tuple[str, str]] = []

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

        # 1. config.contributors & config.publisher
        for field in ("contributors", "publisher"):
            cur.execute("UPDATE config SET value = ? WHERE name = ?", (TARGET_NAME, field))
            assert cur.rowcount == 1, f"Expected 1 row updated for config.{field}"
            changes.append((f"config.{field}", f"Set to '{TARGET_NAME}'"))

        # 2. config.about
        raw_about = cur.execute("SELECT value FROM config WHERE name = 'about'").fetchone()[0]
        about_bytes = isinstance(raw_about, bytes)
        orig_about = raw_about.decode("utf-8") if about_bytes else raw_about
        new_about, n_about = re.subn(
            r"(Original build/audit scripts by )([^.\r\n\\]+?)( are licensed under AGPL-3\.0-or-later)",
            rf"\g<1>{TARGET_NAME}\g<3>",
            orig_about,
            count=1,
        )
        assert n_about == 1, f"Expected 1 replacement in config.about, got {n_about}"
        assert brace_depth(new_about) == brace_depth(orig_about), "config.about brace depth mismatch"
        cur.execute(
            "UPDATE config SET value = ? WHERE name = 'about'",
            (new_about.encode("utf-8") if about_bytes else new_about,),
        )
        changes.append(("config.about", f"Replaced script attribution with '{TARGET_NAME}'"))

        # 3. Appendix (tid=24331)
        raw_app = cur.execute("SELECT data FROM content WHERE topic_id = ?", (APPENDIX_TID,)).fetchone()[0]
        app_bytes = isinstance(raw_app, bytes)
        orig_app = raw_app.decode("utf-8") if app_bytes else raw_app

        new_app, n_tagged = re.subn(
            r"(tagged by )([^.,}]+?)([.,}])",
            rf"\g<1>{TARGET_NAME}\g<3>",
            orig_app,
        )
        assert n_tagged == 3, f"Expected 3 'tagged by' replacements in Appendix, got {n_tagged}"

        # Append dated changelog entry
        changelog_body = f"standardized personal attribution fields in module metadata and Appendix to {TARGET_NAME}."
        new_line = (
            r"\pard\sb0\sa120\li0\fi0 {\plain\f0\fs20\b 2 January 2027 (attribution): }"
            r"{\plain\f0\fs20 " + rtf_escape(changelog_body) + r"}\par"
        )
        idx = new_app.rfind("}")
        assert idx != -1, "Missing closing brace in Appendix RTF"
        prefix = new_app[:idx]
        if not prefix.endswith("\n"):
            prefix += "\n"
        new_app = prefix + new_line + "\n" + new_app[idx:]

        assert brace_depth(new_app) == brace_depth(orig_app), (
            f"Appendix brace depth mismatch: {brace_depth(orig_app)} -> {brace_depth(new_app)}"
        )
        cur.execute(
            "UPDATE content SET data = ? WHERE topic_id = ?",
            (new_app.encode("utf-8") if app_bytes else new_app, APPENDIX_TID),
        )
        changes.append((f"content.topic_id={APPENDIX_TID}", f"Replaced {n_tagged} attribution strings with '{TARGET_NAME}' and appended changelog entry"))

        conn.commit()
        ic = cur.execute("PRAGMA integrity_check;").fetchall()
        assert ic == [("ok",)], f"SQLite integrity_check failed: {ic}"
        conn.close()
        print("Updated TGBEL attribution metadata; brace depths preserved; PRAGMA integrity_check = ok")

        with zipfile.ZipFile(OUT_ZIP, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            zf.write(out_twm_path, arcname=OUT_TWM)
        print(f"Wrote {OUT_ZIP} ({os.path.getsize(OUT_ZIP):,} bytes)")

    CSV_OUT.parent.mkdir(parents=True, exist_ok=True)
    with open(CSV_OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["location", "change"])
        w.writerows(changes)
    print(f"Wrote {CSV_OUT}")


if __name__ == "__main__":
    main()
