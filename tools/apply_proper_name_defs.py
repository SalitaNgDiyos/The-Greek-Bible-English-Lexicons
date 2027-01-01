#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-or-later
# Copyright (C) 2027 Teofilo
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU Affero General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.

"""Replace Rahlfs-only stubs (69), Swete-only stubs (7), terse category-only
LXX proper-name definitions (373), and add the missing G2136 (Euodia)
definition in GBL-EPV. Outputs a new timestamped .dct.zip, CSV change log,
and Excel (.xlsx) report of actual changes made."""

from __future__ import annotations

import csv
import glob
import os
import re
import sqlite3
import tempfile
import zipfile
from pathlib import Path

OUT_TAG = "2027-01-01_1726"
OUT_TWM = f"GBL-EPV_{OUT_TAG}.dct.twm"
OUT_ZIP = f"GBL-EPV_{OUT_TAG}.dct.zip"
CSV_OUT = Path("change-logs") / f"GBL-EPV_proper_name_defs_{OUT_TAG}.csv"
XLSX_OUT = Path("change-logs") / f"GBL-EPV_proper_name_defs_{OUT_TAG}.xlsx"

CATEGORY_LABELS = {
    "rahlfs_stub": "Rahlfs-only proper-name stub",
    "swete_stub": "Swete-only proper-name stub",
    "terse_category": "Terse category-only LXX proper name",
    "missing_nt_def": "Missing NT/LXX definition",
}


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


def strip_rtf(s: str) -> str:
    s = re.sub(r"\\u(-?\d+)\s?", lambda m: chr(int(m.group(1)) % 65536), s)
    s = re.sub(r"\\par\b", "\n", s)
    s = re.sub(r"\{\\\*\\fldinst[^}]*\}", "", s)
    s = re.sub(r"\\[a-zA-Z]+-?\d*\s?", "", s)
    return s.replace("{", "").replace("}", "")


def extract_meta(rtf: str) -> tuple[str, str, str, str]:
    plain = strip_rtf(rtf)
    hw = ""
    for ln in plain.splitlines():
        ln = ln.strip()
        if not ln or ln.startswith("Segoe UI") or ln.startswith(";"):
            continue
        hw = ln
        break
    m_pos = re.search(r"Part of Speech:\s*(.+)", plain)
    pos = m_pos.group(1).strip() if m_pos else ""
    m_def = re.search(
        r"(?:^|\n)Definition:\s*\n(.*?)(?=\n(?:LSJ Definition:|BDB Definition:|Thayer Definition:|ISBE Definition:|OT \(LXX\) Occurrences:|NT Occurrences:|Related Word:|Usage:|See also:|Note:|McClintock|Online Bible|Gill)|\Z)",
        plain,
        re.S,
    )
    old_def = " ".join(m_def.group(1).strip().split()) if m_def else "(none)"
    m_vs = re.search(
        r"(?:NT|OT \(LXX\)) Occurrences:.*?\n(.*?)(?=\n(?:TR =|R = Rahlfs|Found only|OT \(LXX\) Occurrences:)|\Z)",
        plain,
        re.S,
    )
    verses = "; ".join(ln.strip() for ln in m_vs.group(1).splitlines() if ln.strip()) if m_vs else ""
    return hw, pos, old_def, verses


def make_def_block(lines: list[str]) -> str:
    parts = [r"\pard\sb0\sa120\li0\fi0 {\plain\f0\fs20\b Definition:}\par"]
    for ln in lines:
        parts.append(
            r"\pard\sb0\sa120\li360\fi-360 {\plain\f0\fs20 "
            + rtf_escape(ln)
            + r"}\par"
        )
    return "\n".join(parts)


DEF_BLOCK_RE = re.compile(
    r"\\pard\\sb0\\sa120\\li0\\fi0 \{\\plain\\f0\\fs20\\b Definition:\}\\par\r?\n"
    r"(?:\\pard\\sb0\\sa120\\li360\\fi-360 \{.*?\}\\par\r?\n?)+",
    re.S,
)

POS_LINE_RE = re.compile(
    r"(\\pard\\sb0\\sa120\\li0\\fi0 \{\\plain\\f0\\fs20\\b Part of Speech: \}\{\\plain\\f0\\fs20 [^}]+\}\\par\r?\n)"
)


def apply_entry_update(strong: str, orig_rtf: str, lines: list[str]) -> str:
    new_block = make_def_block(lines) + "\n"
    if DEF_BLOCK_RE.search(orig_rtf):
        new_rtf, n = DEF_BLOCK_RE.subn(lambda _: new_block, orig_rtf, count=1)
        assert n == 1, f"{strong}: expected 1 Definition block replacement, got {n}"
    else:
        assert strong == "G2136", f"{strong}: missing Definition block unexpectedly"
        new_rtf, n = POS_LINE_RE.subn(lambda m: m.group(1) + new_block, orig_rtf, count=1)
        assert n == 1, f"{strong}: failed to insert Definition block after Part of Speech"
    assert brace_depth(new_rtf) == brace_depth(orig_rtf), (
        f"{strong}: brace depth mismatch {brace_depth(orig_rtf)} -> {brace_depth(new_rtf)}"
    )
    return new_rtf


def write_excel(rows: list[dict[str, str]], out_path: Path) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()

    # Summary sheet
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum["A1"] = f"GBL-EPV {OUT_TAG} — Lexicon Definition Changes Report"
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    ws_sum["A3"] = "Category"
    ws_sum["B3"] = "Entries Updated"
    for cell in (ws_sum["A3"], ws_sum["B3"]):
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="left", vertical="center")

    counts: dict[str, int] = {}
    for r in rows:
        counts[r["category"]] = counts.get(r["category"], 0) + 1
    row_idx = 4
    for cat_label, cnt in counts.items():
        ws_sum.cell(row=row_idx, column=1, value=cat_label)
        ws_sum.cell(row=row_idx, column=2, value=cnt)
        row_idx += 1
    ws_sum.cell(row=row_idx, column=1, value="Total").font = Font(bold=True)
    ws_sum.cell(row=row_idx, column=2, value=len(rows)).font = Font(bold=True)
    ws_sum.column_dimensions["A"].width = 40
    ws_sum.column_dimensions["B"].width = 18

    # Changes sheet
    ws = wb.create_sheet(title="Changes")
    headers = [
        "Strong's #",
        "Greek & Transliteration",
        "Part of Speech",
        "Category",
        "Verses",
        "Old Definition",
        "New Definition",
    ]
    ws.append(headers)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    alt_fill = PatternFill("solid", fgColor="F5F8FC")
    for idx, r in enumerate(rows, start=2):
        vals = [
            r["strong"],
            r["headword"],
            r["pos"],
            r["category"],
            r["verses"],
            r["old_definition"],
            r["new_definition"],
        ]
        ws.append(vals)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=idx, column=col_idx)
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if idx % 2 == 1:
                cell.fill = alt_fill

    widths = [12, 28, 22, 32, 26, 48, 72]
    for col_idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(rows) + 1}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


REPLACE_DEF: dict[str, dict[str, object]] = {
    "G2136": {
        "category": "missing_nt_def",
        "lines": [
            "1) Euodia (\"prosperous journey\"), a Christian woman in the church at Philippi whom Paul urges to agree in the Lord with Syntyche (Phil 4:2).",
            "2) In the LXX (εὐοδία, common noun): a good journey, prosperous way, success (Prov 25:15)."
        ]
    },
    "G6240": {
        "category": "terse_category",
        "lines": [
            "1) Canaanite woman (Chananitis): the unnamed Canaanite mother of Shaul, son of Simeon (Gen 46:10), and Bath-shua (daughter of Shua), the Canaanite wife of Judah and mother of Er, Onan, and Shelah (1 Chr 2:3).",
            "2) Canaanite (feminine adjective), of the language of Canaan ('the Canaanite tongue') spoken by five cities in Egypt in Isaiah's prophecy (Isa 19:18)."
        ]
    },
    "G6254": {
        "category": "terse_category",
        "lines": [
            "Shuni (Saunis), third-listed son of Gad, numbered among Jacob's descendants who went down to Egypt (Gen 46:16; cf. Num 26:15)."
        ]
    },
    "G6256": {
        "category": "terse_category",
        "lines": [
            "Eri (Aēdeis in Brenton; Aēdis in Rahlfs/Swete; Hebrew עֵרִי), fifth-listed son of Gad, numbered among Jacob's descendants who went down to Egypt (Gen 46:16; cf. Num 26:16)."
        ]
    },
    "G6263": {
        "category": "terse_category",
        "lines": [
            "1) Heber (Chobor in Rahlfs/Brenton; Chobōr in Swete; Hebrew חֶבֶר), son of Beriah and grandson of Asher, listed among Jacob's descendants who went down to Egypt (Gen 46:17; cf. Num 26:45; 1 Chr 7:31).",
            "2) Becher (Chobōr in Rahlfs/Swete; Bochor in Brenton; Hebrew בֶּכֶר), second son of Benjamin, listed among Jacob's descendants who went down to Egypt (Gen 46:21)."
        ]
    },
    "G6266": {
        "category": "terse_category",
        "lines": [
            "1) Syrian / Aramean woman (Syra): the Aramean concubine of Manasseh who bore Machir (father of Gilead) and Asriel (Gen 46:20 LXX; 1 Chr 7:14).",
            "2) Syrian (Aramean) women, listed among the foreign wives and concubines of King Solomon (1 Kgs 11:1 LXX)."
        ]
    },
    "G6268": {
        "category": "terse_category",
        "lines": [
            "Shuthelah (Soutalaam), son of Ephraim and father of Edem (MT Eran), listed in the LXX expansion of Jacob's descendants in Egypt (Gen 46:20 LXX; absent from MT Gen 46:20, cf. Num 26:35-36; 1 Chr 7:20)."
        ]
    },
    "G6274": {
        "category": "terse_category",
        "lines": [
            "Ehi (Anchis in Rahlfs/Brenton; Ancheis in Swete; Hebrew אֵחִי), listed in the MT as a son of Benjamin and in the LXX as a son of Bela (grandson of Benjamin) among Jacob's descendants who went down to Egypt (Gen 46:21; cf. Ahiram in Num 26:38)."
        ]
    },
    "G6276": {
        "category": "terse_category",
        "lines": [
            "Muppim (Mamphim in Brenton; Mamphin in Rahlfs; Mamphein in Swete; Hebrew מֻפִּים), listed in the MT as a son of Benjamin and in the LXX as a son of Bela (grandson of Benjamin) among Jacob's descendants who went down to Egypt (Gen 46:21; cf. Shephupham in Num 26:39)."
        ]
    },
    "G6382": {
        "category": "terse_category",
        "lines": [
            "Phoenician woman (Phoinissa, rendering Hebrew הַכְּנַעֲנִית, 'the Canaanite woman'), the unnamed Canaanite/Phoenician mother of Shaul, son of Simeon (Exod 6:15; cf. Gen 46:10)."
        ]
    },
    "G7066": {
        "category": "terse_category",
        "lines": [
            "1) Helon (Chailōn; Hebrew חֵלוֹן), father of Eliab, the leader (chief) of the tribe of Zebulun during the wilderness census, tabernacle dedication offerings, and march from Sinai (Num 1:9; 2:7; 7:24, 29; 10:16).",
            "2) Holon (Chailōn; Hebrew חוֹלוֹן), a Moabite city on the plateau (Mishor) named in Jeremiah's oracle of judgment against Moab (Jer 31:21 LXX; MT Jer 48:21)."
        ]
    },
    "G7069": {
        "category": "terse_category",
        "lines": [
            "Pedahzur (Phadasour; Hebrew פְּדָהצוּר), father of Gamaliel, the leader (chief) of the tribe of Manasseh during the wilderness census (Num 1:10; cf. Num 2:20; 7:54, 59; 10:23)."
        ]
    },
    "G7074": {
        "category": "terse_category",
        "lines": [
            "Pagiel (Phagaiēl; Hebrew פַּגְעִיאֵל), son of Ochran (LXX Echran), the leader (chief) of the tribe of Asher during the wilderness census, tabernacle dedication offerings, and march from Sinai (Num 1:13; 2:27; 7:72, 77; 10:26)."
        ]
    },
    "G7082": {
        "category": "terse_category",
        "lines": [
            "Aaron (Ararōn, a typographical/orthographic variant of Ἀαρών in Brenton's LXX text), brother of Moses and first high priest of Israel, to whom with Moses the LORD gave the commands for the wilderness census (Num 1:54)."
        ]
    },
    "G7085": {
        "category": "terse_category",
        "lines": [
            "Divisions / ranks / standards (tagmata, plural of the common noun τάγμα, rendering Hebrew דֶּגֶל, 'standard/division'; misclassified as a proper name in Brenton's tagging), referring to the camp division of Reuben on the south side of the tabernacle (Num 2:10)."
        ]
    },
    "G7088": {
        "category": "terse_category",
        "lines": [
            "Pagiel (LXX Phageel, MT פַּגְעִיאֵל), son of Ocran (LXX Echran), leader of the tribe of Asher in the wilderness census, camp arrangement, and Tabernacle dedication offerings (Num 2:27; 7:72, 77; 10:26)."
        ]
    },
    "G7131": {
        "category": "terse_category",
        "lines": [
            "Midianite (LXX Madianites, MT מִדְיָנִי), a member of the people of Midian; used of Reuel (LXX Ragouel), father of Hobab (LXX Iobab/Obab) and father-in-law of Moses (Num 10:29)."
        ]
    },
    "G7155": {
        "category": "terse_category",
        "lines": [
            "Cushite / Ethiopian woman (LXX Aithiopis, MT כֻּשִׁית), the wife whom Moses married, on account of whom Miriam and Aaron spoke against him (Num 12:1)."
        ]
    },
    "G7184": {
        "category": "terse_category",
        "lines": [
            "Anak (LXX Enach, MT עֲנָק), ancestor of the giant race of the Anakim (descendants Ahiman, Sheshai, and Talmai) dwelling at Hebron and reported by the Israelite spies in Canaan (Num 13:22, 28; LXX 13:23, 29 in Swete)."
        ]
    },
    "G7185": {
        "category": "terse_category",
        "lines": [
            "Zoan (LXX Tanin / Tanis, MT צֹעַן), an ancient city in the Nile Delta of Egypt; Hebron in Canaan was built seven years before Zoan in Egypt (Num 13:22; LXX 13:23 in Swete)."
        ]
    },
    "G7205": {
        "category": "terse_category",
        "lines": [
            "On (LXX Aun, MT אוֹן), son of Peleth (LXX Phaleth), a Reubenite who joined Korah, Dathan, and Abiram in their rebellion against Moses (Num 16:1)."
        ]
    },
    "G7240": {
        "category": "terse_category",
        "lines": [
            "Ianen (LXX Swete/Brenton Ἰανήν), a station in the plains of Moab on Israel's route from Bamoth toward the summit of Pisgah overlooking the desert (Num 21:20); an LXX proper-name rendering (textual corruption) corresponding to MT \"the valley\" (הַגַּיְא, Rahlfs νάπην)."
        ]
    },
    "G7349": {
        "category": "terse_category",
        "lines": [
            "Bela (LXX Bale, MT בֶּלַע), firstborn son of Benjamin and founder of the Benjamite clan of the Belaites (LXX Βαλεϊ), father of Ard/Addar, Naaman, and other tribal chiefs (Num 26:38, 40 [LXX 26:42, 44]; 1 Chr 7:6–7; 8:1, 3)."
        ]
    },
    "G7420": {
        "category": "terse_category",
        "lines": [
            "Etham (LXX Bouthan, MT אֵתָם), an encampment of Israel on the edge of the wilderness between Succoth and Pi-hahiroth during the Exodus (Num 33:6–7)."
        ]
    },
    "G7421": {
        "category": "terse_category",
        "lines": [
            "Pi-hahiroth / Hahiroth (LXX στόμα Εϊρωθ / Εϊρωθ, Swete Ἐπιρώθ, MT פִּי הַחִירֹת / הַחִירֹת), an encampment of Israel opposite Baal-zephon and Migdol just before crossing the Red Sea (Num 33:7–8)."
        ]
    },
    "G7439": {
        "category": "terse_category",
        "lines": [
            "Moseroth (LXX Masourouth / Massourouth, MT מֹסֵרוֹת), a wilderness encampment of Israel between Hashmonah (LXX Selmona) and Bene-jaakan (LXX Banaia) (Num 33:30–31)."
        ]
    },
    "G7444": {
        "category": "terse_category",
        "lines": [
            "Ezion-geber (LXX Gesiongaber / Gasiongaber, MT עֶצְיֹן גָּבֶר), a port and encampment near Elath on the Gulf of Aqaba in Edom: a wilderness station of Israel (Num 33:35–36; Deut 2:8) and the Red Sea shipyard where Solomon and later Jehoshaphat built fleets (1 Kgs 9:26; 22:48 [MT/LXX 22:49]; 2 Chr 8:17; 20:36)."
        ]
    },
    "G7452": {
        "category": "terse_category",
        "lines": [
            "Beth-jeshimoth (LXX Aisimoth, MT בֵּית הַיְשִׁמֹת), a place in the plains of Moab by the Jordan marking one end of Israel's final wilderness encampment (Num 33:49)."
        ]
    },
    "G7453": {
        "category": "terse_category",
        "lines": [
            "Abel-shittim (LXX Belsattim / Belsa, MT אָבֵל הַשִּׁטִּים), a place in the plains of Moab by the Jordan marking the southern end of Israel's final wilderness encampment from Beth-jeshimoth (Num 33:49)."
        ]
    },
    "G7455": {
        "category": "terse_category",
        "lines": [
            "Akrabbim (LXX Akrabin, MT עַקְרַבִּים, \"scorpions\"), the steep mountain pass (\"ascent of Akrabbim\") south of the Dead Sea marking the southern boundary of Canaan and Judah and the border of the Amorites (Num 34:4; Josh 15:3; Judg 1:36)."
        ]
    },
    "G7470": {
        "category": "terse_category",
        "lines": [
            "1) Ephod (LXX Rahlfs Ουφι, Swete/Brenton Σουφί, MT אֵפֹד), father of Hanniel (LXX Aniel), the leader of the tribe of Manasseh appointed to help apportion Canaan (Num 34:23).",
            "2) Zuph (LXX Σουφι, MT צוּף), a Kohathite Levite, son of Elkanah and father of Nahath/Toah, an ancestor of the prophet Samuel (1 Chr 6:26 [MT 6:11])."
        ]
    },
    "G7474": {
        "category": "terse_category",
        "lines": [
            "Ahihud (LXX Achior, MT אֲחִיהוּד), son of Shelomi (LXX Selemi), leader of the tribe of Asher appointed to help apportion the land of Canaan (Num 34:27)."
        ]
    },
    "G7509": {
        "category": "terse_category",
        "lines": [
            "1) Anakim (LXX Enakim, MT עֲנָקִים), a race of tall, formidable giants dwelling in Canaan (especially Hebron, Debir, and the Philistine coast), compared to the Emim and Rephaim and largely driven out by Joshua and Caleb (Deut 2:10–11, 21; Josh 11:21–22; 14:12, 15).",
            "2) In LXX historical and prophetic texts, Αινακιμ / Ενακιμ also appears as a proper-name rendering of unrelated Hebrew expressions: in 1 Kgs 15:22 (εἰς Αινακιμ) for MT \"none was exempted\" (אֵין נָקִי), and in Jer 47:5 (LXX 29:5) and Jer 49:4 (LXX 30:20) for MT \"their valley / valleys\" (עִמְקָם / עֲמָקִים)."
        ]
    },
    "G7524": {
        "category": "terse_category",
        "lines": [
            "Mishor (LXX Misor, MT מִישׁוֹר, \"tableland / plain\"), the elevated plateau of Transjordan north of the Arnon River formerly ruled by Sihon king of the Amorites and allotted to Reuben, also named in Jeremiah's oracle against Moab (Deut 3:10; Josh 13:9, 16–17, 21; 21:36; Jer 48:21 [LXX 31:21])."
        ]
    },
    "G7556": {
        "category": "terse_category",
        "lines": [
            "Anak (LXX Enak, MT עֲנָק), ancestor of the giant race of the Anakim (sons Sheshai, Ahiman, and Talmai) centered at Kiriath-arba (Hebron), driven out by Caleb and Judah (Deut 9:2; Josh 15:13–14; 21:11; Judg 1:10, 20); in Swete Josh 15:3, Ἔννακ is a textual variant for Zin (MT צִן, Rahlfs Σεννα)."
        ]
    },
    "G7628": {
        "category": "terse_category",
        "lines": [
            "Edomite / Idumaean (LXX Idoumaios, MT אֲדֹמִי / אֱדוֹם), a descendant of Esau and inhabitant of Edom (Idumaea): Israel was commanded not to abhor an Edomite as a brother (Deut 23:7 [MT 23:8]); subjected by David (2 Sam 8:14; 1 Chr 18:13); also applied to Doeg the Edomite (Ps 52 title [LXX 51:2]), Hadad the Edomite adversary of Solomon (1 Kgs 11:14, 17), the Edomites who settled Elath (2 Kgs 16:6), and enemies in Ps 83:6 (LXX 82:7); in Rahlfs Judg 1:36 ὁ Ιδουμαῖος is an LXX variant on the Amorite border."
        ]
    },
    "G7763": {
        "category": "terse_category",
        "lines": [
            "Piram (LXX Phidon, MT פִּרְאָם), the Amorite king of Jarmuth who joined Adoni-zedek's five-king coalition against Gibeon and was defeated by Joshua (Josh 10:3)."
        ]
    },
    "G7769": {
        "category": "terse_category",
        "lines": [
            "Beth-horon (LXX Oronin, MT בֵּית־חוֹרֹן), the strategic mountain pass northwest of Gibeon along whose ascent and descent Joshua pursued the five Amorite kings while the Lord cast great hailstones upon them (Josh 10:10–11)."
        ]
    },
    "G7789": {
        "category": "terse_category",
        "lines": [
            "Naphoth-dor / Naphath-dor (LXX Phenaeddor / Napheddor, MT נָפוֹת דּוֹר / נָפַת דּוֹר), the coastal highland district around Dor on the Mediterranean coast whose king joined the northern Canaanite coalition and was defeated by Joshua (Josh 11:2; 12:23)."
        ]
    },
    "G7793": {
        "category": "terse_category",
        "lines": [
            "1) Mount Halak (LXX Chelcha / Achel, MT הָהָר הֶחָלָק, \"the bare mountain\"), a mountain rising toward Seir that marked the southern limit of Joshua's conquest of Canaan (Josh 11:17; 12:7).",
            "2) Iddo (LXX Rahlfs Αχελ, MT עִדּוֹ), father of Ahinadab, Solomon's district governor in Mahanaim (1 Kgs 4:14)."
        ]
    },
    "G7799": {
        "category": "terse_category",
        "lines": [
            "Beth-jeshimoth (LXX Aseimoth / Asimoth, MT בֵּית הַיְשִׁמוֹת), a town in the Arabah near the northeastern end of the Dead Sea marking the eastern border of Sihon's territory (Josh 12:3)."
        ]
    },
    "G7801": {
        "category": "terse_category",
        "lines": [
            "Geshurites (LXX Gesouri, Swete Γεργεσεί, MT הַגְּשׁוּרִי), an Aramean people inhabiting Geshur in northeastern Transjordan whose border marked the limit of Og's kingdom of Bashan (Josh 12:5)."
        ]
    },
    "G7802": {
        "category": "terse_category",
        "lines": [
            "Maacathites (LXX Swete/Brenton Machei / Machi, Rahlfs Μαχατι, MT הַמַּעֲכָתִי), a people inhabiting Maacah near Mount Hermon on the border of Og's kingdom of Bashan (Josh 12:5)."
        ]
    },
    "G7805": {
        "category": "terse_category",
        "lines": [
            "Elath / Elad (LXX Brenton Ἠλάθ, Swete Ἠλάδ), a Canaanite royal city whose king was defeated by Joshua (Josh 12:16); a Codex Vaticanus textual variant corresponding to Makkedah (MT מַקֵּדָה, Rahlfs Μακηδα, where MT Josh 12:16 lists Makkedah and Bethel)."
        ]
    },
    "G7808": {
        "category": "terse_category",
        "lines": [
            "Lasharon / Sharon (LXX Swete/Brenton Ἀρώκ, Rahlfs Σαρων, MT לַשָּׁרוֹן), a Canaanite city or coastal district coupled with Aphek (\"Aphek of Sharon\") whose king was defeated by Joshua (Josh 12:18)."
        ]
    },
    "G7809": {
        "category": "terse_category",
        "lines": [
            "Meron (LXX Brenton Μαμβρώθ, Swete Μαμρώθ, Rahlfs Μαρρων, MT מְראוֹן), the second element of Shimron-meron (MT שִׁמְרוֹן מְראוֹן), treated in the LXX as a separate northern Canaanite city whose king was defeated by Joshua (Josh 12:20)."
        ]
    },
    "G7810": {
        "category": "terse_category",
        "lines": [
            "Taanach (LXX Brenton Ζαχάκ, Swete Ζακάχ, Rahlfs Ταναχ, MT תַּעְנַךְ), a Canaanite royal city in the Jezreel Valley whose king was defeated by Joshua (Josh 12:21)."
        ]
    },
    "G7811": {
        "category": "terse_category",
        "lines": [
            "Megiddo (LXX Swete/Brenton Μαρεδώθ, Rahlfs Μαγεδων, MT מְגִדּוֹ), a Canaanite royal city in the Jezreel Valley whose king was defeated by Joshua (Josh 12:21 in MT/Swete; Josh 12:22 in Brenton)."
        ]
    },
    "G7812": {
        "category": "terse_category",
        "lines": [
            "Jokneam (LXX Swete/Brenton Ἰεκόμ, Rahlfs Ιεκοναμ, MT יָקְנְעָם), a Canaanite royal city near Mount Carmel (τοῦ Χερμελ) whose king was defeated by Joshua (Josh 12:22)."
        ]
    },
    "G7814": {
        "category": "terse_category",
        "lines": [
            "Naphath-dor (LXX Brenton Φεννεαλδώρ, Swete Φεννεδδώρ, Rahlfs Ναφεδδωρ, MT נָפַת דּוֹר), the coastal highland district of Dor whose king was defeated by Joshua (Josh 12:23)."
        ]
    },
    "G7815": {
        "category": "terse_category",
        "lines": [
            "Goiim (LXX Brenton Γεΐ, Swete Γεεί, Rahlfs Γωιμ, MT גּוֹיִם, \"nations\"), a district or people of Gilgal (LXX \"Galilee\") whose king was defeated by Joshua (Josh 12:23)."
        ]
    },
    "G7821": {
        "category": "terse_category",
        "lines": [
            "Gazite (LXX Gazaios, MT עַזָּתִי), an inhabitant of the Philistine city of Gaza, one of the five Philistine lordships on the southwestern coastal plain (Josh 13:3), whose men surrounded Samson in Gaza (Judg 16:2)."
        ]
    },
    "G7822": {
        "category": "terse_category",
        "lines": [
            "Ashdodite (LXX Azotios, MT אַשְׁדּוֹדִי), an inhabitant of the Philistine city of Ashdod (Azotus), one of the five Philistine lordships (Josh 13:3), who found Dagon fallen before the ark of God (1 Sam 5:3)."
        ]
    },
    "G7823": {
        "category": "terse_category",
        "lines": [
            "Ashkelonite (LXX Askalonites, MT אַשְׁקְלוֹנִי), an inhabitant of the Philistine city of Ashkelon, one of the five Philistine lordships (Josh 13:3); in LXX 1 Sam 5:10, Ἀσκαλωνῖται renders the citizens of Ekron (MT עֶקְרוֹן) who cried out when the ark was brought to them."
        ]
    },
    "G7824": {
        "category": "terse_category",
        "lines": [
            "Gittite (LXX Geththaios / Getthaios, MT גִּתִּי), an inhabitant of the Philistine city of Gath, one of the five Philistine lordships on the southwestern coastal plain (Josh 13:3)."
        ]
    },
    "G7827": {
        "category": "terse_category",
        "lines": [
            "Gebalites (LXX Rahlfs Γαβλι, Brenton Γαβλιάθ, Swete Γαλιάθ, MT הַגִּבְלִי), the inhabitants of Gebal (Byblos) on the Phoenician coast, named among the unconquered northern territories remaining to be possessed (Josh 13:5)."
        ]
    },
    "G7829": {
        "category": "terse_category",
        "lines": [
            "Misrephoth-maim (LXX Rahlfs Μασερεφωθμαιμ, Brenton Μασερὲθ Μεμφωμαὶμ, Swete Μασερεθμεμφωνμάιμ, MT מִשְׂרְפוֹת מַיִם), a coastal locality near Sidon in northern Canaan marking the extent of the Sidonian territory remaining to be allotted (Josh 13:6)."
        ]
    },
    "G7831": {
        "category": "terse_category",
        "lines": [
            "Dibon / Medeba (LXX Rahlfs Δαιβαν [after Μαιδαβα], Brenton Μαιδαβάν, Swete Δαιδαβάν, MT מֵידְבָא עַד־דִּיבוֹן), a town on the Transjordanian tableland (Mishor) marking the extent of the territory allotted to Reuben and Gad (Josh 13:9; Swete and Brenton telescope \"from Medeba to Dibon\" into a single name)."
        ]
    },
    "G7832": {
        "category": "terse_category",
        "lines": [
            "Gilead (LXX Galaaditis, MT גִּלְעָד), the highland region east of the Jordan River allotted to Gad, Reuben, and the half-tribe of Manasseh (Josh 13:11; 17:1; Judg 10:8; 1 Sam 31:11; 1 Chr 26:31; 2 Chr 18:2–3; Ezek 47:18; Amos 1:13; Obad 1:19; Mic 7:14; Zech 10:10)."
        ]
    },
    "G7837": {
        "category": "terse_category",
        "lines": [
            "Bamoth-baal (LXX Rahlfs Βαμωθβααλ, Swete/Brenton Βαιμὼν Βάαλ, MT בָּמוֹת בַּעַל), a town on the Transjordanian tableland (Mishor) allotted to the tribe of Reuben (Josh 13:17)."
        ]
    },
    "G7838": {
        "category": "terse_category",
        "lines": [
            "Beth-baal-meon (LXX Rahlfs οἴκου Βεελμων, Swete/Brenton οἴκου Μεελβώθ, MT בֵּית בַּעַל מְעוֹן), a town on the Transjordanian tableland (Mishor) allotted to the tribe of Reuben (Josh 13:17)."
        ]
    },
    "G7840": {
        "category": "terse_category",
        "lines": [
            "Mephaath (LXX Rahlfs Μεφααθ, Swete Μαιφάαθ, Brenton Μαιφαάδ, MT מֵיפָעַת), a town on the Transjordanian tableland allotted to the tribe of Reuben (Josh 13:18)."
        ]
    },
    "G7843": {
        "category": "terse_category",
        "lines": [
            "Mountain of the Valley (LXX Rahlfs Εμακ, Swete/Brenton Ἐνάβ, MT הַר הָעֵמֶק), a ridge in the territory of Reuben east of the Jordan where Zereth-shahar stood (Josh 13:19; the LXX treats Hebrew הָעֵמֶק, \"the valley\", as a proper name Εμακ / corrupted Ἐνάβ)."
        ]
    },
    "G7844": {
        "category": "terse_category",
        "lines": [
            "Beth-peor (LXX Baithphogor, MT בֵּית פְּעוֹר), a town in the territory of Reuben east of the Jordan near the slopes of Pisgah (Josh 13:20)."
        ]
    },
    "G7845": {
        "category": "terse_category",
        "lines": [
            "Beth-jeshimoth (LXX Rahlfs Βαιθασιμωθ, Swete Βαιθθασεινώθ, Brenton Βαιτθασεινώθ, MT בֵּית הַיְשִׁמוֹת), a town in the territory of Reuben east of the Jordan near the northeastern end of the Dead Sea (Josh 13:20)."
        ]
    },
    "G7847": {
        "category": "terse_category",
        "lines": [
            "Reba (LXX Robe, MT רֶבַע), one of the five Midianite chiefs (vassals of Sihon king of the Amorites) slain by Moses alongside Evi, Rekem, Zur, and Hur (Josh 13:21; cf. Num 31:8)."
        ]
    },
    "G7853": {
        "category": "terse_category",
        "lines": [
            "Enadom (LXX Swete/Brenton Ἐναδώμ), a Codex Vaticanus textual corruption in the list of Gadite valley towns east of the Jordan (Josh 13:27), corresponding to MT \"in the valley\" (בָּעֵמֶק, Rahlfs ἐν Εμεκ)."
        ]
    },
    "G7854": {
        "category": "terse_category",
        "lines": [
            "Beth-haram (LXX Swete Ὀθαργαεί, Brenton Ὀθαργαΐ, Rahlfs Βαιθαραμ, MT בֵּית הָרָם), a town in the Jordan valley east of the Jordan allotted to the tribe of Gad (Josh 13:27; corrupted in Codex Vaticanus)."
        ]
    },
    "G7855": {
        "category": "terse_category",
        "lines": [
            "Beth-nimrah (LXX Rahlfs Βαιθαναβρα, Swete/Brenton Βαινθαναβρά, MT בֵּית נִמְרָה), a town in the Jordan valley east of the Jordan allotted to the tribe of Gad (Josh 13:27)."
        ]
    },
    "G7864": {
        "category": "terse_category",
        "lines": [
            "Zin (LXX Brenton Σενά, Rahlfs Σεννα, MT צִן), the wilderness locality south of the Ascent of Akrabbim along the southern boundary of the tribe of Judah (Josh 15:3)."
        ]
    },
    "G7867": {
        "category": "terse_category",
        "lines": [
            "Azmon (LXX Swete/Brenton Σελμωνάν, Rahlfs Ασεμωνα, MT עַצְמוֹן), a border station along the southern boundary of Judah leading out to the Brook of Egypt (Josh 15:4)."
        ]
    },
    "G7869": {
        "category": "terse_category",
        "lines": [
            "Beth-hoglah (LXX Rahlfs Βαιθαγλα, Swete/Brenton Βαιθαγλαάμ, MT בֵּית חָגְלָה), a town near the mouth of the Jordan on the northern boundary of the tribe of Judah (Josh 15:6)."
        ]
    },
    "G7873": {
        "category": "terse_category",
        "lines": [
            "En-rogel (LXX πηγὴ Ρωγηλ, \"Spring of Rogel\", MT עֵין רֹגֵל), a spring just southeast of Jerusalem on the boundary between Judah and Benjamin (Josh 15:7; 18:16), where Jonathan and Ahimaaz waited for intelligence during Absalom's rebellion (2 Sam 17:17) and near which Adonijah held his coronation feast by the Serpent's Stone (1 Kgs 1:9)."
        ]
    },
    "G7877": {
        "category": "terse_category",
        "lines": [
            "1) Kiriath-jearim (LXX πόλις Ιαριμ / Γαβαωθιαριμ, MT קִרְיַת יְעָרִים, \"City of Forests\"), a Gibeonite city on the boundary between Judah and Benjamin (also called Baalah / Kiriath-baal), from which David brought up the ark of God (Josh 15:9–10, 60; 18:28; 1 Chr 13:5).",
            "2) Harum (LXX Ιαριμ, MT הָרֻם), a man of Judah listed in the genealogy of Coz as father of Aharhel / brother of Rechab (1 Chr 4:8).",
            "3) Jehoiarib (LXX Swete Ἰαρείμ, MT יְהוֹיָרִיב), head of the first priestly division chosen by lot under David (1 Chr 24:7).",
            "4) Jarib (LXX Swete Ἰαρείμ, MT יָרִיב), a priest of the sons of Jeshua son of Jozadak who agreed to put away his foreign wife in Ezra's reform (Ezra 10:18).",
            "5) Jareb (LXX Rahlfs βασιλεὺς Ιαριμ, MT מֶלֶךְ יָרֵב, \"the great king\" or \"King Jareb\"), the Assyrian king to whom Ephraim sent envoys and tribute (Hos 5:13; 10:6)."
        ]
    },
    "G7883": {
        "category": "terse_category",
        "lines": [
            "Botthanis (LXX Brenton Βοτθανίς, Swete Βοθθανείς), a Codex Vaticanus textual corruption in Josh 15:19 for Golathmain (Rahlfs Γολαθμαιν), the LXX proper-name transliteration of Hebrew גֻּלֹּת מָיִם (\"springs of water\") requested by Achsah from her father Caleb."
        ]
    },
    "G7884": {
        "category": "terse_category",
        "lines": [
            "Golathmain / Gonaithlan (LXX Rahlfs Γολαθμαιν, Swete/Brenton Γοναιθλάν), the LXX proper-name transliteration of Hebrew גֻּלֹּת מָיִם (\"springs of water\"), denoting the upper and lower springs in the Negeb of Judah given by Caleb to his daughter Achsah (Josh 15:19)."
        ]
    },
    "G7885": {
        "category": "terse_category",
        "lines": [
            "Kabzeel (LXX Rahlfs/Swete Καιβαισελεηλ, Brenton Βαισελεήλ, MT קַבְצְאֵל), the first town listed in the Negeb of Judah on the border of Edom (Josh 15:21; numbered 15:22 in Brenton)."
        ]
    },
    "G7888": {
        "category": "terse_category",
        "lines": [
            "Hazor-ithnan (LXX Asorionain), a town in the Negeb of Judah (Josh 15:23), fusing into one Greek name the two MT towns Hazor and Ithnan (חָצוֹר וְיִתְנָן)."
        ]
    },
    "G7889": {
        "category": "terse_category",
        "lines": [
            "Mainam (LXX Μαιναμ), a town in the Negeb of Judah (Josh 15:24 in Rahlfs; 15:23 in Swete/Brenton), an LXX textual variant standing in the place of Ziph / Telem (MT זִיף וָטֶלֶם)."
        ]
    },
    "G7890": {
        "category": "terse_category",
        "lines": [
            "Bealoth (LXX Balmainan, MT בְּעָלוֹת), a town in the Negeb of Judah listed with its villages (Josh 15:24)."
        ]
    },
    "G7895": {
        "category": "terse_category",
        "lines": [
            "1) Sithri (LXX Rahlfs Σετρι, MT סִתְרִי), a Kohathite Levite, son of Uzziel and cousin of Moses and Aaron (Exod 6:22).",
            "2) Seri (LXX Σερι / Σερεί), a town in the Negeb of Judah listed before Beth-pelet (Josh 15:27), corresponding in the MT to Hazar-gaddah (חֲצַר גַּדָּה).",
            "3) Adriel (LXX Swete Σερεί, MT עַדְרִיאֵל), son of Barzillai the Meholathite, whose five sons by Saul's daughter were handed over by David to the Gibeonites (2 Sam 21:8)."
        ]
    },
    "G7896": {
        "category": "terse_category",
        "lines": [
            "Beth-pelet (LXX Brenton Βαιφαλάθ, Rahlfs/Swete Βαιφαλαδ, MT בֵּית פָּלֶט), a town in the Negeb of Judah (Josh 15:27)."
        ]
    },
    "G7899": {
        "category": "terse_category",
        "lines": [
            "Iim (LXX Bakok, MT עִיִּים), a town in the Negeb of Judah listed between Baalah and Ezem (Josh 15:29)."
        ]
    },
    "G7900": {
        "category": "terse_category",
        "lines": [
            "Eltolad (LXX Elboydad, MT אֶלְתּוֹלַד), a town in the Negeb of Judah listed before Chesil (LXX Bethel) and Hormah (Josh 15:30)."
        ]
    },
    "G7902": {
        "category": "terse_category",
        "lines": [
            "Madmannah (LXX Macharim, MT מַדְמַנָּה), a town in the Negeb of Judah listed between Ziklag and Sansannah (Josh 15:31)."
        ]
    },
    "G7904": {
        "category": "terse_category",
        "lines": [
            "Lebaoth (LXX Labos, MT לְבָאוֹת), a town in the Negeb of Judah listed before Shilhim and Ain/Rimmon (Josh 15:32)."
        ]
    },
    "G7906": {
        "category": "terse_category",
        "lines": [
            "Ain and Rimmon / En-rimmon (LXX Eromoth, MT עַיִן וְרִמּוֹן), a town in the Negeb of Judah closing the Negeb town list (Josh 15:32; the LXX renders Rimmon / Ain-rimmon as Ερωμωθ)."
        ]
    },
    "G7908": {
        "category": "terse_category",
        "lines": [
            "Zorah (LXX Raa, MT צָרְעָה), a town in the Shephelah (lowland) of Judah listed between Eshtaol and Ashnah (Josh 15:33)."
        ]
    },
    "G7910": {
        "category": "terse_category",
        "lines": [
            "Ramen (LXX Ραμεν), a town in the Shephelah (lowland) of Judah (Josh 15:34), standing first in the LXX quartet (Ραμεν, Τανω, Ιλουθωθ, Μαιανι) corresponding to MT Zanoah, En-gannim, Tappuah, and Enam (זָנוֹחַ, עֵין גַּנִּים, תַּפּוּחַ, הָעֵינָם)."
        ]
    },
    "G7911": {
        "category": "terse_category",
        "lines": [
            "Tano (LXX Τανω), a town in the Shephelah (lowland) of Judah (Josh 15:34), standing second in the LXX quartet (Ραμεν, Τανω, Ιλουθωθ, Μαιανι) corresponding to MT Zanoah, En-gannim, Tappuah, and Enam (likely a transposed variant of Zanoah, MT זָנוֹחַ)."
        ]
    },
    "G7912": {
        "category": "terse_category",
        "lines": [
            "Ilouthoth (LXX Ιλουθωθ), a town in the Shephelah (lowland) of Judah (Josh 15:34), standing third in the LXX quartet (Ραμεν, Τανω, Ιλουθωθ, Μαιανι) corresponding to MT Tappuah (תַּפּוּחַ) in the sequence Zanoah, En-gannim, Tappuah, and Enam."
        ]
    },
    "G7913": {
        "category": "terse_category",
        "lines": [
            "Enam (LXX Maiani, MT הָעֵינָם, or En-gannim), a town in the Shephelah (lowland) of Judah closing the four-town sequence in Josh 15:34."
        ]
    },
    "G7915": {
        "category": "terse_category",
        "lines": [
            "Membra (LXX Μεμβρα), a town in the Shephelah (lowland) of Judah listed between Adullam and Socoh (Josh 15:35); an LXX-only addition with no direct counterpart in the MT."
        ]
    },
    "G7922": {
        "category": "terse_category",
        "lines": [
            "Migdal-gad (LXX Brenton Μαγαδαλγάδ, Rahlfs Μαγαδαγαδ, Swete Μαγαδὰ Γάδ, MT מִגְדַּל־גָּד), a town in the Shephelah (lowland) of Judah listed after Zenan and Hadashah (Josh 15:37)."
        ]
    },
    "G7923": {
        "category": "terse_category",
        "lines": [
            "Dilean (LXX Brenton Δαλάδ, Rahlfs/Swete Δαλαλ, MT דִּלְעָן), a town in the Shephelah (lowland) of Judah listed before Mizpeh and Joktheel (Josh 15:38)."
        ]
    },
    "G7926": {
        "category": "terse_category",
        "lines": [
            "Bozkath (LXX Basedoth, MT בָּצְקַת), a town in the Shephelah (lowland) of Judah listed between Lachish and Eglon (Josh 15:39)."
        ]
    },
    "G7927": {
        "category": "terse_category",
        "lines": [
            "Eglon (LXX Ideadalea, MT עֶגְלוֹן), a town in the Shephelah (lowland) of Judah listed after Lachish and Bozkath (Josh 15:39; heavily corrupted in the LXX)."
        ]
    },
    "G7936": {
        "category": "terse_category",
        "lines": [
            "Ashan / Iphtah (LXX Anoch), a town in the Shephelah (lowland) of Judah (Josh 15:43 in Rahlfs; 15:42 in Swete/Brenton), corresponding to MT Ashan (עָשָׁן, v. 42) or Iphtah (יִפְתָּח, v. 43)."
        ]
    },
    "G7942": {
        "category": "terse_category",
        "lines": [
            "Mareshah (LXX Βαθησαρ / Βαθησά, MT מָרֵאשָׁה), a town in the Shephelah (lowland) of Judah listed after Keilah and Achzib (Josh 15:44; corrupted in the LXX)."
        ]
    },
    "G7943": {
        "category": "terse_category",
        "lines": [
            "Gemna (LXX Γεμνα), a coastal locality near Ekron and Ashdod in Judah's allotment (Josh 15:46), where the LXX renders MT \"even to the sea / westward\" (וָיָמָּה) as a proper place name (often associated with Jabneel/Jamnia)."
        ]
    },
    "G7948": {
        "category": "terse_category",
        "lines": [
            "Anab (LXX Anon, MT עֲנָב), a town in the hill country of Judah listed before Eshtemoh and Anim (Josh 15:50)."
        ]
    },
    "G7949": {
        "category": "terse_category",
        "lines": [
            "Eshtemoh (LXX Rahlfs/Swete Εσκαιμαν, split in Brenton into Ἐς καὶ Μάν, MT אֶשְׁתְּמֹה), a town in the hill country of Judah listed between Anab and Anim (Josh 15:50)."
        ]
    },
    "G7951": {
        "category": "terse_category",
        "lines": [
            "Holon (LXX Chalou, MT חֹלֹן), a town in the hill country of Judah listed between Goshen and Giloh (Josh 15:51)."
        ]
    },
    "G7952": {
        "category": "terse_category",
        "lines": [
            "1) Giloh (LXX Channa, MT גִּלֹה), a town in the hill country of Judah listed after Goshen and Holon (Josh 15:51).",
            "2) Canneh (LXX Rahlfs Χαννα, MT כַּנֵּה), a Mesopotamian trading city named alongside Haran among the merchants of Tyre (Ezek 27:23)."
        ]
    },
    "G7954": {
        "category": "terse_category",
        "lines": [
            "Arab (LXX Airem, MT אֲרַב), a town in the hill country of Judah listed before Dumah/Rumah and Eshan (Josh 15:52)."
        ]
    },
    "G7955": {
        "category": "terse_category",
        "lines": [
            "Dumah (LXX Remna; Heb. Dumah, likely reflecting a resh/dalet variant Rumah), a town in the hill country of Judah in the Hebron district, listed with Arab and Eshan (Josh 15:52)."
        ]
    },
    "G7956": {
        "category": "terse_category",
        "lines": [
            "Janum (LXX Iemain; Heb. Yanum, Ketiv Yanim), a town in the hill country of Judah in the Hebron district, listed with Beth-tappuah and Aphekah (Josh 15:53)."
        ]
    },
    "G7957": {
        "category": "terse_category",
        "lines": [
            "Beth-tappuah (LXX Baithachou; Heb. Beth-tappuah), a town in the hill country of Judah near Hebron, listed with Janum and Aphekah (Josh 15:53)."
        ]
    },
    "G7958": {
        "category": "terse_category",
        "lines": [
            "Aphekah (LXX Phakoua; Heb. Apheqah), a town in the hill country of Judah in the Hebron district, listed with Janum and Beth-tappuah (Josh 15:53)."
        ]
    },
    "G7962": {
        "category": "terse_category",
        "lines": [
            "Ziph (LXX Ozib; Heb. Ziph), a town in the hill country of Judah southeast of Hebron, listed with Maon, Carmel, and Juttah (Josh 15:55)."
        ]
    },
    "G7964": {
        "category": "terse_category",
        "lines": [
            "1) Jezreel (LXX Iariel; Heb. Yizre'el), a town in the hill country of Judah listed with Jokdeam and Zanoah (Josh 15:56; distinct from Jezreel in Issachar).",
            "2) Iariel, an LXX-only reading (\"valley of Iariel,\" φάραγγα Ιαριηλ) along the border between Ephraim and Manasseh near the brook Kanah (Josh 17:9, where MT reads \"south of the brook\" without a second proper name)."
        ]
    },
    "G7965": {
        "category": "terse_category",
        "lines": [
            "Jokdeam (LXX Arikam / Iarikam; Heb. Yoqde'am), a town in the hill country of Judah listed with Jezreel and Zanoah (Josh 15:56)."
        ]
    },
    "G7966": {
        "category": "terse_category",
        "lines": [
            "Zanoah (LXX Zakanaim; Heb. Zanoah), a town in the hill country of Judah listed with Jezreel and Jokdeam (Josh 15:56; distinct from Zanoah in the Shephelah, Josh 15:34)."
        ]
    },
    "G7973": {
        "category": "terse_category",
        "lines": [
            "Beth-anoth (LXX Baithanam; Heb. Beth-anoth), a town in the hill country of Judah north of Hebron, listed with Maarath and Eltekon (Josh 15:59)."
        ]
    },
    "G7974": {
        "category": "terse_category",
        "lines": [
            "Eltekon (LXX Thekoum; Heb. Elteqon), a town in the hill country of Judah listed with Maarath and Beth-anoth (Josh 15:59)."
        ]
    },
    "G7975": {
        "category": "terse_category",
        "lines": [
            "Tekoa (LXX Theko; Heb. Teqoa), a prominent town in the hill country of Judah south of Bethlehem: heading the eleven-city Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton), and in Swete's LXX of 1 Chr 11:28 denoting the hometown of David's mighty man Ira son of Ikkesh (\"the Tekoite\")."
        ]
    },
    "G7978": {
        "category": "terse_category",
        "lines": [
            "Kulon (LXX Koulon; absent from MT, often identified with Qalunya / Mozah west of Jerusalem), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7979": {
        "category": "terse_category",
        "lines": [
            "Tatam (LXX Tatam; absent from MT), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7980": {
        "category": "terse_category",
        "lines": [
            "Thobes (LXX Brenton Thobes, Rahlfs Eobes; absent from MT, often identified with Sobah west of Jerusalem), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7981": {
        "category": "terse_category",
        "lines": [
            "Carem (LXX Karem; absent from MT, commonly identified with Ein Kerem / Beth-haccerem west of Jerusalem), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7982": {
        "category": "terse_category",
        "lines": [
            "Galem (LXX Galem; absent from MT, often associated with Gallim or Beit Jala near Bethlehem), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7983": {
        "category": "terse_category",
        "lines": [
            "Thether (LXX Thether; absent from MT, often identified with Bether / Battir southwest of Jerusalem), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7984": {
        "category": "terse_category",
        "lines": [
            "Manocho (LXX Manocho; absent from MT, often identified with Manahath / Malha southwest of Jerusalem), one of eleven hill-country towns of Judah in the Bethlehem district preserved only in the LXX addition at Josh 15:59 (Josh 15:59a/60 in Brenton)."
        ]
    },
    "G7987": {
        "category": "terse_category",
        "lines": [
            "Baddargis (LXX Baddargis / Baddargeis), an LXX proper-name rendering at the head of Judah's wilderness town list (Josh 15:61), corresponding to the MT heading bammidbar (\"in the wilderness\") treated as a town name (yielding seven cities in LXX instead of six in MT)."
        ]
    },
    "G7989": {
        "category": "terse_category",
        "lines": [
            "Secacah (LXX Aichioza; Heb. Sekakah), a town in the wilderness of Judah near the Dead Sea (Josh 15:61 in Rahlfs and MT; Josh 15:62 in Swete and Brenton)."
        ]
    },
    "G7990": {
        "category": "terse_category",
        "lines": [
            "Nibshan (LXX Naphlazon; Heb. Nibshan), a town in the wilderness of Judah near the Dead Sea (Josh 15:62)."
        ]
    },
    "G7992": {
        "category": "terse_category",
        "lines": [
            "Engedi (LXX Ankades; Heb. En-gedi), an oasis town in the wilderness of Judah on the western shore of the Dead Sea (Josh 15:62)."
        ]
    },
    "G7993": {
        "category": "terse_category",
        "lines": [
            "Ataroth of the Archites (LXX Achatarothi / Chatarothi; Heb. ha-Arki Ataroth), a border landmark on the southern boundary of the sons of Joseph (Ephraim) west of Bethel (Josh 16:2)."
        ]
    },
    "G7994": {
        "category": "terse_category",
        "lines": [
            "Japhletites (LXX Aptalim; Heb. ha-Yaphleti), a clan territory on the southern boundary of the sons of Joseph (Ephraim), east of Lower Beth-horon (Josh 16:3)."
        ]
    },
    "G7996": {
        "category": "terse_category",
        "lines": [
            "Addar / Ataroth-addar (LXX Erok, separated from Ataroth as \"Ataroth and Erok\"; Heb. Atroth-addar), a landmark on the eastern/southern boundary of Ephraim extending to Upper Beth-horon (Josh 16:5)."
        ]
    },
    "G7997": {
        "category": "terse_category",
        "lines": [
            "Gezer (LXX Gazara; Heb. Gezer), an ancient fortified Canaanite and Levitical city on the southwestern border of Ephraim: named along Ephraim's boundary (Josh 16:5; cf. MT Josh 16:3), allotted with its pasturelands to the Kohathite Levites (Josh 21:21), and marking the western limit of David's pursuit of the Philistines from Gibeon (1 Chr 14:16)."
        ]
    },
    "G7999": {
        "category": "terse_category",
        "lines": [
            "Therma (LXX Therma), an LXX-only border name on the northern boundary of Ephraim between Michmethath (Ikasmon) and Taanath-shiloh (Josh 16:6, where MT has no corresponding second proper name)."
        ]
    },
    "G8003": {
        "category": "terse_category",
        "lines": [
            "Macho (LXX Macho), a landmark on the eastern border of Ephraim near Ataroth and Jericho (Josh 16:7, corresponding in position to MT \"from Janoah\" / Naarah)."
        ]
    },
    "G8006": {
        "category": "terse_category",
        "lines": [
            "Abiezer / Iezer (LXX Swete/Brenton Iezi, Rahlfs Iezer; Heb. Abiezer, cf. Iezer in Num 26:30), a son (clan head) of Gilead/Manasseh whose descendants received a territorial allotment among the remaining male clans of Manasseh (Josh 17:2)."
        ]
    },
    "G8009": {
        "category": "terse_category",
        "lines": [
            "Shemida (LXX Symarim; Heb. Shemida), a son (clan head) of Manasseh whose descendants received a territorial allotment among the remaining male clans of Manasseh (Josh 17:2)."
        ]
    },
    "G8011": {
        "category": "terse_category",
        "lines": [
            "Manasseh (LXX Anassa, a Greek textual variant of Manasseh in the phrase \"from Anassa,\" ἀπὸ Ανασσα), referring to the tribe of Manasseh whose ten territorial portions fell west of the Jordan besides Gilead and Bashan (Josh 17:5)."
        ]
    },
    "G8012": {
        "category": "terse_category",
        "lines": [
            "Labek (LXX Labek, in \"the plain of Labek,\" πεδίον Λαβεκ), an LXX-only place name in the Transjordanian allotment of Manasseh near Gilead, arising from a transliteration/misreading of the Hebrew preposition lebad (\"besides\" the land of Gilead) in MT Josh 17:5."
        ]
    },
    "G8015": {
        "category": "terse_category",
        "lines": [
            "Iassib (LXX Iassib), an LXX proper-name rendering on the southern border of Manasseh near En-tappuah (πηγὴν Θαφθωθ), arising from a transliteration of Hebrew yoshebe (\"inhabitants of\" En-tappuah) in MT Josh 17:7."
        ]
    },
    "G8024": {
        "category": "terse_category",
        "lines": [
            "Naphath (LXX Mapheta / Napheta; Heb. ha-Naphet, \"the height/ridge\" in sheloshet ha-naphet, \"the three heights\"), a district of Canaanite towns within Issachar and Asher assigned to Manasseh, rendered in the LXX as \"the third part of Napheta/Mapheta\" (Josh 17:11)."
        ]
    },
    "G8029": {
        "category": "terse_category",
        "lines": [
            "1) Madbaritis (LXX Mabdaritis / Madbareitis; from Heb. midbar, \"wilderness\"), the wilderness of Beth-aven forming the western terminus of the northern boundary of Benjamin (Josh 18:12; MT \"the wilderness of Beth-aven\").",
            "2) In Swete's LXX of Josh 5:6, \"the desert of Madbaritis\" (τῇ ἐρήμῳ τῇ Μαδβαρείτιδι), denoting the wilderness through which Israel wandered before entering Canaan (MT \"in the wilderness\")."
        ]
    },
    "G8030": {
        "category": "terse_category",
        "lines": [
            "Beth-aven (LXX Baithon; Heb. Beth-awen), a town and adjacent wilderness in Benjamin near Bethel and Michmash: marking the western end of Benjamin's northern boundary (Josh 18:12), near the Philistine camp at Michmash (1 Sam 13:5 Rahlfs), and the area through which the battle passed during Israel's victory under Saul and Jonathan (1 Sam 14:23 Rahlfs)."
        ]
    },
    "G8031": {
        "category": "terse_category",
        "lines": [
            "Ataroth-addar (LXX Maatarob / Maatarothorech; Heb. Atroth-addar), a border town on the northern boundary of Benjamin (shared with Ephraim), by the hill south of Lower Beth-horon (Josh 18:13)."
        ]
    },
    "G8032": {
        "category": "terse_category",
        "lines": [
            "Kiriath (LXX Brenton Kariath, in \"Kariath Baal\"; Heb. Qiryath-ba'al, \"city of Baal\"), the first element of Kiriath-baal (also called Kiriath-jearim), a town of Judah marking the western and southern turning point of Benjamin's boundary (Josh 18:14-15 Brenton; written as one word Kariathbaal in Rahlfs)."
        ]
    },
    "G8034": {
        "category": "terse_category",
        "lines": [
            "Gasin (LXX Gasin), an LXX-only landmark on the southern boundary of Benjamin between Kiriath-baal and the spring of the waters of Nephtoah (Josh 18:15, where MT reads \"westward,\" yammah, without a proper name)."
        ]
    },
    "G8036": {
        "category": "terse_category",
        "lines": [
            "1) Emek (LXX Emek; from Heb. emeq, \"valley\"), the Jordan Valley in the territory of Gad containing Beth-haram, Beth-nimrah, Succoth, and Zaphon (Josh 13:27 Rahlfs; MT \"in the valley\").",
            "2) Emek-rephaim / Valley of Rephaim (LXX Emekraphain / Emek Raphain; Heb. Emeq Repha'im), the valley north of the Valley of Hinnom on the southern boundary of Benjamin near Jerusalem (Josh 18:16 Rahlfs/Brenton)."
        ]
    },
    "G8037": {
        "category": "terse_category",
        "lines": [
            "Valley of Hinnom (LXX Gaienna; Heb. Ge Hinnom, the source of NT \"Gehenna\"), the deep ravine south of Jerusalem along the southern boundary of Benjamin, descending by the southern slope of the Jebusite to En-rogel (Josh 18:16)."
        ]
    },
    "G8038": {
        "category": "terse_category",
        "lines": [
            "Jebusite / Jebus (LXX Iebousai; Heb. ha-Yebusi), the pre-Israelite city and inhabitants of Jerusalem, whose southern slope (\"shoulder of the Jebusite\") formed a landmark on the southern boundary of Benjamin (Josh 18:16)."
        ]
    },
    "G8041": {
        "category": "terse_category",
        "lines": [
            "Adummim (LXX Aithamin; Heb. Adummim), a steep pass (\"the ascent of Adummim\") on the road between Jerusalem and Jericho, marking the southern boundary of Benjamin opposite Geliloth (Josh 18:17)."
        ]
    },
    "G8043": {
        "category": "terse_category",
        "lines": [
            "Emek-keziz (LXX Amekasis; Heb. Emeq Qetsits), a town in the eastern territory of Benjamin listed with Jericho and Beth-hoglah (Josh 18:21)."
        ]
    },
    "G8044": {
        "category": "terse_category",
        "lines": [
            "Beth-arabah (LXX Baithabara; Heb. Beth ha-Arabah), a border town in the Jordan Valley allotted to Benjamin (Josh 18:22; also listed on the northern border of Judah in Josh 15:6, 61)."
        ]
    },
    "G8045": {
        "category": "terse_category",
        "lines": [
            "Bethel (LXX Besana, a Greek textual variant standing in the slot of MT Beth-el), a town in the eastern group of cities allotted to Benjamin, listed after Beth-arabah and Zemaraim (Josh 18:22)."
        ]
    },
    "G8047": {
        "category": "terse_category",
        "lines": [
            "Chephar-ammoni (LXX Karapha, appearing alongside Kephira and Moni as a doublet/split of Heb. Kephar ha-Ammoni), a town in the eastern group of cities allotted to Benjamin (Josh 18:24)."
        ]
    },
    "G8050": {
        "category": "terse_category",
        "lines": [
            "Mizpeh (LXX Massema; Heb. ha-Mitspeh), a town in the western group of cities allotted to Benjamin (Josh 18:26)."
        ]
    },
    "G8051": {
        "category": "terse_category",
        "lines": [
            "Miron (LXX Miron), a town in the western group of cities allotted to Benjamin, appearing in Josh 18:26 in the slot of MT Chephirah (as an LXX textual variant)."
        ]
    },
    "G8053": {
        "category": "terse_category",
        "lines": [
            "Phira (LXX Phira), a town in the western group of cities allotted to Benjamin (Josh 18:27, corresponding to MT Chephirah of v. 26 or a shortened form of Irpeel in v. 27)."
        ]
    },
    "G8054": {
        "category": "terse_category",
        "lines": [
            "Kaphan (LXX Kaphan), a town in the western group of cities allotted to Benjamin (Josh 18:27, an LXX form in the section corresponding to MT Rekem and Irpeel)."
        ]
    },
    "G8056": {
        "category": "terse_category",
        "lines": [
            "Zelah (LXX Selekan; Heb. Tsela), a town in the western group of cities allotted to Benjamin (placed in Josh 18:27 in LXX; Josh 18:28 in MT, where it is followed by Haeleph)."
        ]
    },
    "G8058": {
        "category": "terse_category",
        "lines": [
            "Jebus (LXX Brenton Iebous; Heb. Yebus), the ancient Jebusite city explicitly identified in the text as Jerusalem, listed among the cities allotted to Benjamin (Josh 18:28)."
        ]
    },
    "G8068": {
        "category": "terse_category",
        "lines": [
            "Beth-marcaboth (LXX Baithmachereb; Heb. Beth-markaboth, \"house of chariots\"), a town in the Negev allotted to Simeon within the territory of Judah (Josh 19:5; cf. 1 Chr 4:31)."
        ]
    },
    "G8069": {
        "category": "terse_category",
        "lines": [
            "Hazar-susah (LXX Sarsousin; Heb. Hatsar-susah, cf. Hatsar-susim in 1 Chr 4:31), a town in the Negev allotted to Simeon within the territory of Judah (Josh 19:5)."
        ]
    },
    "G8072": {
        "category": "terse_category",
        "lines": [
            "Thalcha (LXX Thalcha), a town in the Negev allotted to Simeon, listed between En-rimmon (Eremmon) and Ether in the LXX of Josh 19:7 (absent from MT Josh 19:7, where Ain and Rimmon are counted separately; often compared with Tochen in 1 Chr 4:32)."
        ]
    },
    "G8077": {
        "category": "terse_category",
        "lines": [
            "Jokneam (LXX Iekman; Heb. Yoqne'am), a town near Mount Carmel whose facing valley/brook marked the western boundary of Zebulun (Josh 19:11)."
        ]
    },
    "G8079": {
        "category": "terse_category",
        "lines": [
            "Chisloth-tabor (LXX Chaselothaith; Heb. Kisloth-tabor), a border town at the foot of Mount Tabor on the eastern boundary of Zebulun, before Daberath (Josh 19:12)."
        ]
    },
    "G8082": {
        "category": "terse_category",
        "lines": [
            "Gath-hepher (LXX Gebere; Heb. Gittah-hepher), a town on the eastern boundary of Zebulun (Josh 19:13; later the hometown of the prophet Jonah, 2 Kgs 14:25)."
        ]
    },
    "G8083": {
        "category": "terse_category",
        "lines": [
            "Eth-kazin (LXX Katasem; Heb. Eth-qatsin), a town (\"city of Katasem\") on the eastern boundary of Zebulun next to Gath-hepher (Josh 19:13)."
        ]
    },
    "G8085": {
        "category": "terse_category",
        "lines": [
            "Matharaoza (LXX Matharaoza / Amathar Aoza), an LXX proper-name rendering on the eastern boundary of Zebulun after Rimmon (Josh 19:13), arising from a transliteration of the Hebrew phrase ha-meto'ar ha-Ne'ah (\"which turns toward Neah\")."
        ]
    },
    "G8090": {
        "category": "terse_category",
        "lines": [
            "Bethlehem of Zebulun (LXX Baithman; Heb. Beth-lehem), a town in Galilee allotted to Zebulun (Josh 19:15; distinct from Bethlehem in Judah)."
        ]
    },
    "G8094": {
        "category": "terse_category",
        "lines": [
            "Hapharaim (LXX Agin, a Greek textual variant in the slot of MT Hapharayim), a town in the territory allotted to Issachar, listed before Shion (Josh 19:19)."
        ]
    },
    "G8096": {
        "category": "terse_category",
        "lines": [
            "Reeroth (LXX Reeroth), an LXX-only town name in the territory allotted to Issachar, listed between Shion and Anaharath (Josh 19:19; absent from MT, likely a doublet/variant of Anaharath or Hapharaim)."
        ]
    },
    "G8097": {
        "category": "terse_category",
        "lines": [
            "Anaharath (LXX Anachereth; Heb. Anaharath), a town in the territory allotted to Issachar (Josh 19:19 in Rahlfs, Swete, and MT; Josh 19:20 in Brenton)."
        ]
    },
    "G8098": {
        "category": "terse_category",
        "lines": [
            "Rabbith (LXX Dabiron, reflecting a dalet/resh variant for Heb. ha-Rabbith), a town in the territory allotted to Issachar, listed with Kishion and Ebez (Josh 19:20)."
        ]
    },
    "G8100": {
        "category": "terse_category",
        "lines": [
            "Ebez (LXX Rebes; Heb. Ebets), a town in the territory allotted to Issachar, listed with Rabbith (Dabiron) and Kishion (Josh 19:20)."
        ]
    },
    "G8102": {
        "category": "terse_category",
        "lines": [
            "En-gannim (LXX Ieon, together with Tomman splitting Heb. En-gannim), a town in the territory allotted to Issachar, listed after Remeth (Josh 19:21)."
        ]
    },
    "G8103": {
        "category": "terse_category",
        "lines": [
            "En-gannim (LXX Tomman, paired with Ieon in the LXX rendering of Heb. En-gannim), a town in the territory allotted to Issachar, listed before En-haddah and Beth-pazzez (Josh 19:21)."
        ]
    },
    "G8105": {
        "category": "terse_category",
        "lines": [
            "Beth-pazzez (LXX Bersaphes; Heb. Beth-patstsets), a town in the territory allotted to Issachar, listed after En-haddah (Josh 19:21)."
        ]
    },
    "G8106": {
        "category": "terse_category",
        "lines": [
            "Tabor (LXX Gaithbor; Heb. Tabor), Mount Tabor or the nearby town marking the northern boundary of Issachar toward Shahazumah, Beth-shemesh, and the Jordan (Josh 19:22)."
        ]
    },
    "G8107": {
        "category": "terse_category",
        "lines": [
            "Helkath (LXX Exeleketh / ἐξ Ελεκεθ, fusing the Greek preposition ἐξ \"from\" with Eleketh; Heb. Helqath), a town on the border of Asher (Josh 19:25; later allotted as a Levitical city, Josh 21:31)."
        ]
    },
    "G8110": {
        "category": "terse_category",
        "lines": [
            "Achshaph (LXX Keaph; Heb. Akshaph), a royal Canaanite city allotted to the territory of Asher (Josh 19:25; cf. Josh 11:1; 12:20)."
        ]
    },
    "G8116": {
        "category": "terse_category",
        "lines": [
            "Ekgai (LXX Brenton Ekgai, Rahlfs ἐκ Γαι, \"from Gai\"), an LXX proper-name rendering before Iphtah-el (Phthaiel) on the border of Asher and Zebulun (Josh 19:27), corresponding to the Hebrew phrase u-be-ge (\"and in the valley of\" Iphtah-el)."
        ]
    },
    "G8118": {
        "category": "terse_category",
        "lines": [
            "Beth-emek (LXX Saphthaibaithme, combining the end of Heb. tsaphonah \"northward\" with Beth-ha-emeq), a border town in the territory of Asher near Neiel (Josh 19:27)."
        ]
    },
    "G8120": {
        "category": "terse_category",
        "lines": [
            "Cabul (LXX Chobamasomel / Χωβα μασομελ; Heb. Kabul mi-semol, \"Cabul on the left/north,\" transliterating the Hebrew directional phrase together with the town name), a border town in the territory of Asher (Josh 19:27)."
        ]
    },
    "G8122": {
        "category": "terse_category",
        "lines": [
            "Hammon (LXX Ememaon; Heb. Hammon), a town in the territory of Asher between Rehob and Kanah, extending toward Great Sidon (Josh 19:28)."
        ]
    },
    "G8124": {
        "category": "terse_category",
        "lines": [
            "Masphassat (LXX Masphassat, in \"the spring of Masphassat and of the Tyrians\"), an LXX proper-name rendering on the northwestern border of Asher (Josh 19:29), arising from a transliteration of Hebrew mibtsar (\"fortified [city]\" of Tyre) in MT Josh 19:29."
        ]
    },
    "G8126": {
        "category": "terse_category",
        "lines": [
            "Apoleb (LXX ἀπὸ Λεβ, fused as Apoleb), a border designation on the Mediterranean coast of Asher before Achzib (Josh 19:29, corresponding to MT me-hebel \"from the region of\" or Mahalab/Ahlab)."
        ]
    },
    "G8128": {
        "category": "terse_category",
        "lines": [
            "Archob (LXX Archob, standing in the slot of MT Ummah, often compared with Acco or Rehob), a town in the territory allotted to Asher, listed with Aphek and Rehob (Josh 19:30)."
        ]
    },
    "G8129": {
        "category": "terse_category",
        "lines": [
            "Rehob (LXX Raau; Heb. Rehob), a town in the territory allotted to Asher, listed with Archob (MT Ummah) and Aphek (Josh 19:30)."
        ]
    },
    "G8130": {
        "category": "terse_category",
        "lines": [
            "1) Heleph (LXX Moolam; Heb. me-Heleph, \"from Heleph\"), a landmark marking the start of the boundary of Naphtali (Josh 19:33).",
            "2) Meshullam (LXX Swete Moollam; Heb. Meshullam), a Benjaminite, father of Sallu (Salom) and son of Hodaviah, among the Benjaminites who dwelt in Jerusalem after the exile (1 Chr 9:7 Swete)."
        ]
    },
    "G8131": {
        "category": "terse_category",
        "lines": [
            "Mola (LXX Mola), a border designation on the boundary of Naphtali before Zaanannim (Josh 19:33), corresponding to the Hebrew phrase me-Elon (\"from the oak/terebinth of\" Zaanannim) treated as a place name."
        ]
    },
    "G8132": {
        "category": "terse_category",
        "lines": [
            "Zaanannim (LXX Besemiin; Heb. be-Tsa'anannim, \"in Zaanannim,\" including the preposition be-), a landmark on the boundary of Naphtali (Josh 19:33; cf. Judg 4:11)."
        ]
    },
    "G8134": {
        "category": "terse_category",
        "lines": [
            "Nekeb / Adami-nekeb (LXX Nabok; Heb. ha-Neqeb, separated from Adami, which appears as Arme), a border town on the boundary of Naphtali (Josh 19:33)."
        ]
    },
    "G8135": {
        "category": "terse_category",
        "lines": [
            "Jabneel (LXX Iephthamai; Heb. Yabne'el), a border town on the boundary of Naphtali before Lakkum (Dodam) and the Jordan (Josh 19:33)."
        ]
    },
    "G8141": {
        "category": "terse_category",
        "lines": [
            "Adamah (LXX Armaith, with dalet/resh confusion for Heb. Adamah), a fortified city allotted to Naphtali, listed with Ramah (Arael) and Hazor (Josh 19:36)."
        ]
    },
    "G8143": {
        "category": "terse_category",
        "lines": [
            "Edrei (LXX Assari; Heb. Edre'i), a fortified city allotted to Naphtali, listed between Kedesh and En-hazor (Josh 19:37; distinct from Edrei in Bashan)."
        ]
    },
    "G8145": {
        "category": "terse_category",
        "lines": [
            "Iron (LXX Keroe; Heb. Yir'on), a fortified city allotted to Naphtali, listed before Migdal-el (Josh 19:38)."
        ]
    },
    "G8146": {
        "category": "terse_category",
        "lines": [
            "Migdal-el / Horem (LXX Megalaarim / Μεγαλα Αριμ, fusing or pairing Heb. Migdal-el and Horem), a fortified city (or pair of cities) allotted to Naphtali, listed between Iron and Beth-anath (Josh 19:38)."
        ]
    },
    "G8147": {
        "category": "terse_category",
        "lines": [
            "Beth-anath (LXX Baiththame; MT Beth-anath בֵּית עֲנָת), a fortified town allotted to the tribe of Naphtali (Josh 19:38)."
        ]
    },
    "G8148": {
        "category": "terse_category",
        "lines": [
            "Beth-shemesh (LXX Thessamys; MT Beth-shemesh בֵּית שֶׁמֶשׁ), a fortified town allotted to the tribe of Naphtali, distinct from the Judahite Beth-shemesh (Josh 19:38)."
        ]
    },
    "G8152": {
        "category": "terse_category",
        "lines": [
            "Eltekeh (LXX Alkatha; MT Eltekeh אֶלְתְּקֵה), a town in the territory allotted to the tribe of Dan (Josh 19:44; cf. Josh 21:23)."
        ]
    },
    "G8153": {
        "category": "terse_category",
        "lines": [
            "Gibbethon (LXX Begethon; MT Gibbethon גִּבְּתוֹן), a town in the territory allotted to the tribe of Dan (Josh 19:44; cf. Josh 21:23; 1 Kgs 15:27)."
        ]
    },
    "G8154": {
        "category": "terse_category",
        "lines": [
            "Baalath (LXX Gebeelan; MT Baalath בַּעֲלָת), a town in the territory allotted to the tribe of Dan (Josh 19:44)."
        ]
    },
    "G8155": {
        "category": "terse_category",
        "lines": [
            "Bene-berak (LXX Banaibakat; MT Bene-berak בְּנֵי־בְרַק), a town in the territory allotted to the tribe of Dan (Josh 19:45)."
        ]
    },
    "G8158": {
        "category": "terse_category",
        "lines": [
            "Leshem-Dan (LXX Lasendan in Brenton; Lasendak in Rahlfs; Lasenndak in Swete), the northern city of Leshem (Laish) renamed Dan (MT Leshem / Dan לֶשֶׁם / דָּן), whose two names the LXX fuses into a single compound name in the account of its capture (Josh 19:47 in MT/Swete/Brenton; Josh 19:48 in Rahlfs)."
        ]
    },
    "G8159": {
        "category": "terse_category",
        "lines": [
            "1) Elon (LXX Elom; MT Elon אֵילוֹן), a Hittite, father of Adah, one of Esau's Canaanite wives (Gen 36:2, Swete LXX).",
            "2) Aijalon / Elon (LXX Elom), a town in the territory of Dan where the Amorites continued to dwell alongside Shaalbim (Josh 19:47 Swete/Brenton; Josh 19:48 Rahlfs, LXX addition parallel to Judg 1:35; MT Aijalon אַיָּלוֹן); also listed in Solomon's second administrative district (1 Kgs 4:9, Swete LXX; MT Elon אֵילוֹן)."
        ]
    },
    "G8251": {
        "category": "terse_category",
        "lines": [
            "Anath (LXX Dinach / Deinach in Swete and Brenton; Rahlfs reads Anath; MT Anath עֲנָת), father of the judge Shamgar (LXX Samagar), who struck down 600 Philistines with an oxgoad and delivered Israel (Judg 3:31, Swete/Brenton LXX)."
        ]
    },
    "G8334": {
        "category": "terse_category",
        "lines": [
            "Berechiah (LXX Barachios; MT Berechiah בֶּרֶכְיָה), son of Iddo (LXX Addo) and father of the prophet Zechariah (Zech 1:7)."
        ]
    },
    "G8362": {
        "category": "terse_category",
        "lines": [
            "Gileadite (LXX Galaadites), a native or inhabitant of Gilead east of the Jordan: used of the judge Jephthah (Judg 11:1, 40; 12:7; also Jair in Judg 10:3 in some LXX witnesses) and of Barzillai of Rogelim, who provisioned King David during Absalom's rebellion and whose name was taken by a post-exilic priestly family (2 Sam 17:27; 19:31 [LXX 19:32]; 1 Kgs 2:7; Ezra 2:61; Neh 7:63)."
        ]
    },
    "G8383": {
        "category": "terse_category",
        "lines": [
            "Nazirite (LXX Nazir / Nazeir, transliterating Hebrew נָזִיר), one consecrated to God by a vow of separation; declared by the angel of the Lord concerning Samson, who was to be a Nazirite to God from the womb (Judg 13:5, Swete/Brenton LXX)."
        ]
    },
    "G8499": {
        "category": "terse_category",
        "lines": [
            "Benjaminite (LXX Ieminaios, reflecting Hebrew יְמִינִי / בֶּן־יְמִינִי), a member of the tribe of Benjamin; used of the runner who brought news of the ark's capture to Shiloh (1 Sam 4:12), of the lineage of Saul's father Kish (1 Sam 9:1), and of Saul describing himself to Samuel (1 Sam 9:21)."
        ]
    },
    "G8515": {
        "category": "terse_category",
        "lines": [
            "Beth-shemite (LXX Baithsamysites), an inhabitant of Beth-shemesh in Judah; used of Joshua (LXX Osee) the Beth-shemite, in whose field stood the great stone where the ark of the covenant rested (1 Sam 6:18)."
        ]
    },
    "G8600": {
        "category": "terse_category",
        "lines": [
            "1) Ephrathite (LXX Ephrathaios), an inhabitant of Ephrathah (Bethlehem-judah), used of Jesse, father of David (1 Sam 17:12, Brenton LXX).",
            "2) In Swete and Brenton LXX at 2 Sam 23:29, attached to Benjamin in the notice of David's mighty man Ittai ('from Gibeah, son of Benjamin the Ephrathite'), a Greek textual variant with no counterpart in MT (which reads simply 'of the Benjaminites')."
        ]
    },
    "G8742": {
        "category": "terse_category",
        "lines": [
            "Carmelitess (LXX Karmelia), a woman of Carmel in Judah; used of Abigail, former wife of Nabal and mother of David's second son Chileab (LXX Dalouia; 2 Sam 3:3)."
        ]
    },
    "G8890": {
        "category": "terse_category",
        "lines": [
            "Shobi (LXX Ouesbi; MT Shobi שֹׁבִי), son of Nahash from Rabbah of the Ammonites, who brought beds, provisions, and supplies to King David at Mahanaim during Absalom's rebellion (2 Sam 17:27)."
        ]
    },
    "G8924": {
        "category": "terse_category",
        "lines": [
            "Gibeonite (LXX Gabaonites), an inhabitant of Gibeon, a remnant of the Amorites with whom Israel had made a covenant: the people avenged by the execution of seven descendants of Saul during the three-year famine under David (2 Sam 21:1-4, 9); also applied to Ishmaiah (LXX Samaias), one of David's mighty men (1 Chr 12:4), and to Melatiah (LXX Maltias), who helped repair Jerusalem's wall (Neh 3:7, Brenton LXX)."
        ]
    },
    "G8963": {
        "category": "terse_category",
        "lines": [
            "Adino (LXX Adinon; MT Adino עֲדִינוֹ, often understood as a textual variant of 'wielded his spear', cf. 1 Chr 11:11), the Eznite (LXX Asonaios), named in the LXX alongside Josheb-basshebeth (LXX Iebosthe) among David's chief mighty men as having drawn his sword against 800 men at one time (2 Sam 23:8)."
        ]
    },
    "G8964": {
        "category": "terse_category",
        "lines": [
            "Eznite (LXX Asonaios; MT ha-Eznite הָעֶצְנִי), the gentilic epithet of Adino (LXX Adinon), one of David's chief mighty men who slew 800 men at one time (2 Sam 23:8)."
        ]
    },
    "G8965": {
        "category": "terse_category",
        "lines": [
            "1) Dodo (LXX Doudi; MT Dodo דּוֹדוֹ / דֹּדוֹ), the Ahohite, father of Eleazar (LXX Eleanan), one of David's three chief mighty men (2 Sam 23:9, Brenton LXX).",
            "2) Dodo of Bethlehem, father of Elhanan (LXX Eleanan), one of David's thirty mighty men (2 Sam 23:24)."
        ]
    },
    "G8969": {
        "category": "terse_category",
        "lines": [
            "Kason (LXX Kason in Rahlfs/Brenton; Kadon in Swete), an LXX proper-name transliteration of Hebrew qatsir (קָצִיר, 'harvest'; MT 'at harvest time'), treated in the Greek as a place to which three of David's thirty mighty men came at the cave of Adullam (2 Sam 23:13)."
        ]
    },
    "G8974": {
        "category": "terse_category",
        "lines": [
            "Shammah (LXX Saima in Swete/Brenton; Samai in Rahlfs; MT Shammah שַׁמָּה), the Harodite (LXX Rhoudaios), one of David's thirty mighty men (2 Sam 23:25, Swete/Brenton LXX)."
        ]
    },
    "G8975": {
        "category": "terse_category",
        "lines": [
            "Harodite (LXX Rhoudaios in Swete/Brenton; Aroudaios and Arodaios in Rahlfs; MT ha-Harodi הַחֲרֹדִי), a native of Harod; epithet of Shammah (and in Rahlfs also Elika) among David's thirty mighty men (2 Sam 23:25)."
        ]
    },
    "G8976": {
        "category": "terse_category",
        "lines": [
            "Paltite (LXX Kelothi in Swete/Brenton; Phelothi in Rahlfs; MT ha-Palti הַפַּלְטִי), epithet of Helez (LXX Selles/Elles), one of David's thirty mighty men (2 Sam 23:26)."
        ]
    },
    "G8977": {
        "category": "terse_category",
        "lines": [
            "Ikkesh (LXX Iska in Brenton; Eiska in Swete; Ekkas in Rahlfs; MT Ikkesh עִקֵּשׁ), the Tekoite, father of Ira (LXX Iras), one of David's thirty mighty men (2 Sam 23:26)."
        ]
    },
    "G8978": {
        "category": "terse_category",
        "lines": [
            "Tekoite (LXX Thekoites), a native of Tekoa in Judah; epithet of Ira son of Ikkesh (LXX Iras/Odouias son of Ekkas/Ekkes), one of David's thirty mighty men and commander of the sixth monthly military division (2 Sam 23:26; 1 Chr 27:9)."
        ]
    },
    "G8979": {
        "category": "terse_category",
        "lines": [
            "Anathothite (LXX Anothites in Swete/Brenton; Anathothites in Rahlfs; MT ha-Anathothi הָעַנְּתֹתִי), a native of Anathoth in Benjamin; epithet of Abiezer, one of David's thirty mighty men (2 Sam 23:27)."
        ]
    },
    "G8980": {
        "category": "terse_category",
        "lines": [
            "Hushathite (LXX Asothites in Rahlfs/Brenton; Anotheites in Swete; MT ha-Hushathi הַחֻשָׁתִי), a member of the clan of Hushah; in MT the epithet of Mebunnai (rendered 'from the sons of the Asothite' in LXX), one of David's thirty mighty men (2 Sam 23:27)."
        ]
    },
    "G8981": {
        "category": "terse_category",
        "lines": [
            "Zalmon (LXX Ellon in Swete/Brenton; Selmon in Rahlfs; MT Zalmon צַלְמוֹן), the Ahohite, one of David's thirty mighty men (2 Sam 23:28, Swete/Brenton LXX)."
        ]
    },
    "G8982": {
        "category": "terse_category",
        "lines": [
            "Ahohite (LXX Aoites; MT ha-Ahohi הָאֲחֹחִי), a member of the Benjaminite clan of Ahoah; epithet of Zalmon (LXX Selmon/Ellon), one of David's thirty mighty men (2 Sam 23:28)."
        ]
    },
    "G8984": {
        "category": "terse_category",
        "lines": [
            "Netophathite (LXX Netophatites in Brenton; Entophateites in Swete; MT ha-Netophathi הַנְּטֹפָתִי), a native of Netophah in Judah; epithet of Maharai (LXX Noere), one of David's thirty mighty men (2 Sam 23:28, Swete/Brenton LXX)."
        ]
    },
    "G8987": {
        "category": "terse_category",
        "lines": [
            "Gibeah (LXX Gabaeth; MT Gibeah גִּבְעַת), a town in the territory of Benjamin, home of David's mighty man Ittai (LXX Eththi/Esthai) son of Ribai (2 Sam 23:29)."
        ]
    },
    "G8989": {
        "category": "terse_category",
        "lines": [
            "Barhumite (LXX Bardiamites in Swete/Brenton; Barsamites in Rahlfs; MT ha-Barhumi הַבַּרְחֻמִי, i.e., of Bahurim), epithet of Azmaveth (LXX Azmoth/Asmoth), one of David's thirty mighty men (2 Sam 23:31 in MT/Rahlfs/Swete; 2 Sam 23:29 in Brenton)."
        ]
    },
    "G8990": {
        "category": "terse_category",
        "lines": [
            "Eliahba (LXX Eliasou; MT Eliahba אֶלְיַחְבָּא), the Shaalbonite, one of David's thirty mighty men (2 Sam 23:32 in MT/Rahlfs; 2 Sam 23:29 in Brenton)."
        ]
    },
    "G8991": {
        "category": "terse_category",
        "lines": [
            "Shaalbonite (LXX Salabonites; MT ha-Shaalboni הַשַּׁעַלְבֹנִי), a native of Shaalbim (Shaalbon); epithet of Eliahba (LXX Eliasou/Emasou), one of David's thirty mighty men (2 Sam 23:32 in MT/Rahlfs/Swete; 2 Sam 23:29 in Brenton)."
        ]
    },
    "G8992": {
        "category": "terse_category",
        "lines": [
            "Shammah (LXX Samnan in Swete/Brenton; Samma in Rahlfs; MT Shammah שַׁמָּה), the Hararite (LXX Harodite), one of David's thirty mighty men (2 Sam 23:33 in MT/Swete; 2 Sam 23:31 in Brenton)."
        ]
    },
    "G8994": {
        "category": "terse_category",
        "lines": [
            "Ahiam (LXX Amnan in Swete/Brenton; Achian in Rahlfs; MT Ahiam אֲחִיאָם), son of Sharar (LXX Arai/Sarad) the Hararite, one of David's thirty mighty men (2 Sam 23:33 in MT/Swete; 2 Sam 23:31 in Brenton)."
        ]
    },
    "G8995": {
        "category": "terse_category",
        "lines": [
            "Hararite (LXX Saraourites in Swete/Brenton; Araourites in Rahlfs; MT ha-Harari הָארָרִי), epithet of Ahiam (LXX Amnan/Achian) son of Sharar, one of David's thirty mighty men (2 Sam 23:33 in MT/Rahlfs/Swete; 2 Sam 23:31 in Brenton)."
        ]
    },
    "G8996": {
        "category": "terse_category",
        "lines": [
            "Eliphelet (LXX Aliphaleth; MT Eliphelet אֱלִיפֶלֶט), son of Ahasbai (LXX 'son of the Asbite') of Maacah, one of David's thirty mighty men (2 Sam 23:34 in MT/Swete; 2 Sam 23:32 in Rahlfs/Brenton)."
        ]
    },
    "G8997": {
        "category": "terse_category",
        "lines": [
            "Ahasbai (LXX Asbites, rendered as a gentilic, 'son of the Asbite'; MT Ahasbai אֲחַסְבַּי), father of Eliphelet (LXX Aliphaleth) of Maacah, one of David's thirty mighty men (2 Sam 23:34 in MT/Swete; 2 Sam 23:32 in Rahlfs/Brenton)."
        ]
    },
    "G8998": {
        "category": "terse_category",
        "lines": [
            "Maacathite (LXX Machachachi in Brenton; Maachati in Rahlfs; MT ha-Maakathi הַמַּעֲכָתִי), a native of Maacah; epithet of the father of Ahasbai/Eliphelet among David's thirty mighty men (2 Sam 23:32 in Brenton; MT 2 Sam 23:34)."
        ]
    },
    "G8999": {
        "category": "terse_category",
        "lines": [
            "Gilonite (LXX Gelonites; MT ha-Giloni הַגִּלֹנִי), a native of Giloh in Judah; epithet of Ahithophel, father of David's mighty man Eliam (LXX Eliab) (2 Sam 23:34 in MT/Swete; 2 Sam 23:32 in Rahlfs/Brenton)."
        ]
    },
    "G9001": {
        "category": "terse_category",
        "lines": [
            "Paarai the Arbite (LXX Ouraioerchi in Swete/Brenton; Rahlfs reads Pharai ho Erchi; MT Paarai ha-Arbi פַּעֲרַי הָאַרְבִּי), one of David's thirty mighty men, whose personal name and gentilic are fused into a single form in Swete and Brenton (2 Sam 23:35 in MT/Swete; 2 Sam 23:33 in Brenton)."
        ]
    },
    "G9002": {
        "category": "terse_category",
        "lines": [
            "Nathan (LXX Nathana in Brenton; Nathan in Rahlfs/Swete; MT Nathan נָתָן), of Zobah, father of Igal (LXX Gaal/Igaal), one of David's thirty mighty men (2 Sam 23:34 in Brenton; MT 2 Sam 23:36)."
        ]
    },
    "G9004": {
        "category": "terse_category",
        "lines": [
            "Gadite (LXX Galaaddi in Brenton 23:34 and Swete 23:36; Gaddi in Rahlfs 23:36; MT Bani ha-Gadi בָּנִי הַגָּדִי, 'Bani the Gadite', rendered 'son of Galaaddi/Gaddi' in LXX), epithet of one of David's thirty mighty men (MT 2 Sam 23:36; Brenton 2 Sam 23:34; note: in Swete 23:34 this tag is also attached to Machachaachei = Maacathite)."
        ]
    },
    "G9006": {
        "category": "terse_category",
        "lines": [
            "Abi-albon (LXX Gadabiel in Swete/Brenton; Abiel in Rahlfs; MT Abi-albon אֲבִי־עַלְבוֹן, cf. 1 Chr 11:32 Abiel), the Arbathite, one of David's thirty mighty men (MT 2 Sam 23:31; Swete 2 Sam 23:30; Brenton 2 Sam 23:36)."
        ]
    },
    "G9007": {
        "category": "terse_category",
        "lines": [
            "Arbathite (LXX Arabothaios in Swete/Brenton; Arabothites in Rahlfs; MT ha-Arbathi הָעַרְבָתִי), a native of Beth-arabah; epithet of Abi-albon (LXX Abiel/Gadabiel), one of David's thirty mighty men (MT/Rahlfs 2 Sam 23:31; Swete 2 Sam 23:30; Brenton 2 Sam 23:36)."
        ]
    },
    "G9009": {
        "category": "terse_category",
        "lines": [
            "Beerothite (LXX Berothaios), a native or inhabitant of Beeroth in Benjamin: used of the Beerothites who fled to Gittaim and lived there as resident aliens (2 Sam 4:3), and of Naharai (LXX Gelorai/Gelore) the Beerothite, armor-bearer of Joab son of Zeruiah and one of David's thirty mighty men (2 Sam 23:37)."
        ]
    },
    "G9010": {
        "category": "terse_category",
        "lines": [
            "Ithrite (LXX Ethiraios in Brenton; Iethiraios in Rahlfs; Aitheiraios in Swete; MT ha-Yithri הַיִּתְרִי), a member of the clan of Jether (Jattir); epithet of Ira (and in Rahlfs also Gareb) among David's thirty mighty men (2 Sam 23:38)."
        ]
    },
    "G9012": {
        "category": "terse_category",
        "lines": [
            "Ithrite (LXX Ethenaios in Brenton; Eththenaios in Swete; MT ha-Yithri הַיִּתְרִי), a Greek textual variant for Iethiraios ('Ithrite'), used as the epithet of Gareb (LXX Gerab), one of David's thirty mighty men (2 Sam 23:38, Swete/Brenton LXX)."
        ]
    },
    "G9044": {
        "category": "terse_category",
        "lines": [
            "Azariah (LXX Orniou; parallel to MT 1 Kgs 4:5 Azariah עֲזַרְיָהוּ), son of Nathan, chief over Solomon's district officers, named in the LXX miscellany summarizing King Solomon's officials (1 Kgs 2:46h Rahlfs/Swete; 1 Kgs 3:1 [2:46h] Brenton)."
        ]
    },
    "G9045": {
        "category": "terse_category",
        "lines": [
            "1) Bashan (LXX Basa, a variant spelling of Basan), the Transjordanian kingdom ruled by Og, king of Bashan (Josh 12:4, Swete LXX).",
            "2) Basa (corresponding to MT Jehoshaphat in 1 Kgs 4:3), son of Achithalam (MT Ahilud), royal recorder under King Solomon in the LXX miscellany of Solomon's officials (1 Kgs 2:46h Rahlfs/Swete; 1 Kgs 3:1 [2:46h] Brenton)."
        ]
    },
    "G9046": {
        "category": "terse_category",
        "lines": [
            "Ahilud (LXX Achithalam; parallel to MT 1 Kgs 4:3 Ahilud אֲחִילוּד), father of Basa (MT Jehoshaphat), King Solomon's royal recorder, in the LXX miscellany of Solomon's officials (1 Kgs 2:46h Rahlfs/Swete; 1 Kgs 3:1 [2:46h] Brenton)."
        ]
    },
    "G9050": {
        "category": "terse_category",
        "lines": [
            "Zabud (LXX Kachour in Swete/Brenton; Rahlfs reads Zabouth; parallel to MT 1 Kgs 4:5 Zabud זָבוּד), son of Nathan, royal counselor ('king's friend') to King Solomon, in the LXX miscellany of Solomon's officials (1 Kgs 2:46h Swete; 1 Kgs 3:1 [2:46h] Brenton)."
        ]
    },
    "G9055": {
        "category": "terse_category",
        "lines": [
            "Shisha (LXX Seba in Brenton; MT Shisha שִׁישָׁא), father of Elihoreph (LXX Eliaph) and Ahijah, royal scribes under King Solomon (1 Kgs 4:3, Brenton LXX)."
        ]
    },
    "G9059": {
        "category": "terse_category",
        "lines": [
            "Saph, an LXX-only personal name (absent from MT 1 Kgs 4:6), father of Eliab, who is listed as over the paternal house among King Solomon's high officials (1 Kgs 4:6)."
        ]
    },
    "G9061": {
        "category": "terse_category",
        "lines": [
            "Ben-hur (LXX Been son of Or, rendering Hebrew ben 'son' both as a proper name Been and as huios 'son'; MT Ben-hur בֶּן־חוּר), King Solomon's district officer in the hill country of Ephraim (1 Kgs 4:8, Brenton LXX)."
        ]
    },
    "G9062": {
        "category": "terse_category",
        "lines": [
            "Hur (LXX Or; MT Hur חוּר), father of Ben-hur (LXX Been son of Or), King Solomon's district officer in the hill country of Ephraim (1 Kgs 4:8, Brenton LXX)."
        ]
    },
    "G9083": {
        "category": "terse_category",
        "lines": [
            "Iddo (LXX Saddo in Brenton; Achel in Rahlfs/Swete; MT Iddo עִדּוֹ), father of Ahinadab, King Solomon's district officer in Mahanaim (1 Kgs 4:14)."
        ]
    },
    "G9175": {
        "category": "terse_category",
        "lines": [
            "Ammonite woman (Ammonitess; LXX Ammanitis), a woman of Ammon: used of the foreign wives King Solomon loved (1 Kgs 11:1), of Naamah the Ammonitess, mother of King Rehoboam (1 Kgs 14:21 Rahlfs/Swete; 2 Chr 12:13), and of the foreign women married by Jews in Nehemiah's day (Neh 13:23)."
        ]
    },
    "G9176": {
        "category": "terse_category",
        "lines": [
            "Hittite woman (LXX Chettaia), a woman of the Hittites: used of the foreign wives King Solomon loved (1 Kgs 11:1) and figuratively of Jerusalem's mother in Ezekiel's oracle ('your father was an Amorite, and your mother a Hittite'; Ezek 16:3, 45)."
        ]
    },
    "G9177": {
        "category": "terse_category",
        "lines": [
            "Amorite woman (LXX Amorraia), a woman of the Amorites; named in the LXX among the foreign wives King Solomon married (1 Kgs 11:1; absent from MT 1 Kgs 11:1)."
        ]
    },
    "G9179": {
        "category": "terse_category",
        "lines": [
            "Eliada (LXX Eliadae; MT Eliada אֶלְיָדָע), father of Rezon (LXX Esrom), the adversary who fled from Hadadezer king of Zobah and opposed King Solomon (1 Kgs 11:14 LXX; MT 1 Kgs 11:23)."
        ]
    },
    "G9187": {
        "category": "terse_category",
        "lines": [
            "Ephraimite (LXX Ephrathi; MT ha-Ephrat[h]i הָאֶפְרָתִי), a member of the tribe of Ephraim; used of Jeroboam son of Nebat of Zeredah (LXX Sarira), Solomon's servant and later first king of the northern kingdom of Israel (1 Kgs 11:26)."
        ]
    },
    "G9195": {
        "category": "terse_category",
        "lines": [
            "Naamah (LXX Naanan; MT Naamah נַעֲמָה, cf. 1 Kgs 14:21, 31), the Ammonite mother of King Rehoboam, identified in the LXX addition at 1 Kgs 12:24a as the daughter of Hanun (LXX Anan/Ana) son of Nahash, king of the Ammonites (1 Kgs 12:24a LXX; absent from MT 1 Kgs 12:24)."
        ]
    },
    "G9218": {
        "category": "terse_category",
        "lines": [
            "Belaan, an LXX Greek textual variant for MT Issachar (יִשָּׂשכָר), naming the house or tribe of Baasha son of Ahijah who conspired against King Nadab of Israel and struck him down at Gibbethon (1 Kgs 15:27)."
        ]
    },
    "G9403": {
        "category": "terse_category",
        "lines": [
            "1) Shallum (LXX Selloum; MT Shallum שַׁלּוּם), son of Jabesh, who conspired against and assassinated King Zechariah of Israel, reigned one month in Samaria, and was killed by Menahem (2 Kgs 15:10, 13-15).",
            "2) Shallum, ancestor of a family of temple gatekeepers who returned from Babylon with Zerubbabel (Ezra 2:42, Brenton LXX).",
            "3) Shallum, a descendant of Bani who put away his foreign wife in Ezra's reform (Ezra 10:42, Brenton LXX)."
        ]
    },
    "G9480": {
        "category": "terse_category",
        "lines": [
            "Shaphan (LXX Sapphan / Saphphan; MT Shaphan שָׁפָן), son of Azaliah (LXX Eselias/Elias) and grandson of Meshullam, royal secretary (scribe) to King Josiah who received the Book of the Law from Hilkiah, read it before the king, and joined the delegation to the prophetess Huldah; father of Ahikam (2 Kgs 22:3, 8, 10, 12, 14)."
        ]
    },
    "G9485": {
        "category": "terse_category",
        "lines": [
            "Tikvah (LXX Thekouan / Thekkouau; MT Tikvah תִּקְוָה), son of Harhas (LXX Aras/Araas), keeper of the wardrobe, and father of Shallum, husband of the prophetess Huldah (note: Swete/Brenton read 'mother of Shallum'; 2 Kgs 22:14, Swete/Brenton LXX)."
        ]
    },
    "G9567": {
        "category": "terse_category",
        "lines": [
            "Ezer (LXX Osar; MT Ezer אֵצֶר), a son of Seir the Horite and father of Bilhan, Zaavan, and Akan (LXX Balaan/Balaam, Zoukan/Zoukam, Iokan/Onan/Akan) in the Edomite genealogy (1 Chr 1:38, 42; cf. Gen 36:21, 27)."
        ]
    },
    "G9607": {
        "category": "terse_category",
        "lines": [
            "1) Onam (LXX Ozom; MT Onam אוֹנָם), son of Jerahmeel of Judah by his second wife Atarah, and father of Shammai and Jada (1 Chr 2:26, 28).",
            "2) Hashem (LXX Osom; MT Hashem הָשֵׁם), the Gizonite (LXX Gennouni), father/family of one of David's mighty men (1 Chr 11:34, Rahlfs LXX)."
        ]
    },
    "G9630": {
        "category": "terse_category",
        "lines": [
            "1) Shallum (LXX Saloum; MT Shallum שַׁלּוּם), son of Sismai (LXX Sosomai) and father of Jekamiah in the Judahite line of Jerahmeel (1 Chr 2:40-41).",
            "2) Shallum (Jehoahaz), fourth son of King Josiah of Judah (1 Chr 3:15).",
            "3) Shallum, son of Kore of the Korahites, chief temple gatekeeper (1 Chr 9:19, Brenton LXX), and ancestor of the returning gatekeeper family (Ezra 2:42 Rahlfs/Swete; Neh 7:45).",
            "4) Shallum, son of Zadok and ancestor of Ezra the scribe in the Aaronic high-priestly line (Ezra 7:2, Rahlfs/Swete LXX).",
            "5) Shallum, a descendant of Bani who put away his foreign wife in Ezra's reform (Ezra 10:42, Rahlfs/Swete LXX).",
            "6) Shallum, son of Hallohesh, ruler of half the district of Jerusalem, who repaired the wall with his daughters (Neh 3:12, Rahlfs LXX)."
        ]
    },
    "G9647": {
        "category": "terse_category",
        "lines": [
            "Bethlehem (LXX Baitha, a Greek doublet/variant in Swete and Brenton alongside Baithalaem = Bethlehem; MT 'Salma the father of Bethlehem'), a town of Judah associated with Salma (LXX Salomon) in the genealogy of Caleb (1 Chr 2:51, Swete/Brenton LXX)."
        ]
    },
    "G9655": {
        "category": "terse_category",
        "lines": [
            "Oumasphae (Rahlfs/Swete Emospheos), an LXX proper-name transliteration of Hebrew u-mishpechoth (וּמִשְׁפְּחוֹת, 'and the clans/families of'), introducing the clans of Kiriath-jearim in the genealogy of Judah (1 Chr 2:53)."
        ]
    },
    "G9656": {
        "category": "terse_category",
        "lines": [
            "Ithrites (LXX Aithalim; MT ha-Yithri הַיִּתְרִי), one of the four clans of Kiriath-jearim in the genealogy of Judah (1 Chr 2:53)."
        ]
    },
    "G9660": {
        "category": "terse_category",
        "lines": [
            "Zorathites (LXX Sarathaioi; MT ha-Tsorathi הַצָּרְעָתִי), inhabitants of Zorah who descended from the clans of Kiriath-jearim in the genealogy of Judah (1 Chr 2:53)."
        ]
    },
    "G9661": {
        "category": "terse_category",
        "lines": [
            "Eshtaolites (LXX Esthaam, 'sons of Esthaam' in Swete/Brenton; Rahlfs reads Esthaolaioi; MT ha-Eshtauli הָאֶשְׁתָּאֻלִי), inhabitants of Eshtaol who descended from the clans of Kiriath-jearim in the genealogy of Judah (1 Chr 2:53)."
        ]
    },
    "G9669": {
        "category": "terse_category",
        "lines": [
            "Kenites (LXX Kinaioi; MT ha-Qinim הַקִּינִים), the families of scribes living at Jabez (Tirathites, Shimeathites, Sucathites) who came from Hammath (LXX Mesema), father of the house of Rechab, in the genealogy of Judah (1 Chr 2:55)."
        ]
    },
    "G9688": {
        "category": "terse_category",
        "lines": [
            "1) Pedaiah (LXX Phadaias; MT Pedaiah פְּדָיָה), a son of King Jeconiah (Jehoiachin) in the royal line of David, and father of Zerubbabel and Shimei (1 Chr 3:18; 1 Chr 3:19 in Brenton LXX).",
            "2) Pedaiah, one of the men who stood at Ezra's left hand during the public reading of the Law in Jerusalem (Neh 8:4)."
        ]
    },
    "G9713": {
        "category": "terse_category",
        "lines": [
            "1) Pelaiah (LXX Phalaia in Rahlfs; Phadaia in Brenton; MT Pelaiah פְּלָיָה), third of the seven sons of Elioenai in the post-exilic line of David (1 Chr 3:24, Rahlfs/Brenton LXX).",
            "2) Pedaiah (LXX Phadaia; Swete Phaladaia; MT Pedaiah פְּדָיָה), father of Joel, chief officer over the half-tribe of Manasseh under David (1 Chr 27:20).",
            "3) Pethahiah (LXX Phadaia; MT Pethahiah פְּתַחְיָה), a Levite who put away his foreign wife in Ezra's reform (Ezra 10:23, Swete LXX).",
            "4) Pedaiah, son of Parosh (LXX Phoros), who repaired a section of Jerusalem's wall (Neh 3:25).",
            "5) Pedaiah, son of Kolaiah and father of Joed, a Benjaminite ancestor of Sallu (Neh 11:7).",
            "6) Pedaiah, a Levite appointed by Nehemiah as one of the treasurers over the temple storehouses (Neh 13:13)."
        ]
    },
    "G9737": {
        "category": "terse_category",
        "lines": [
            "Naarah (LXX Aoda, gen. Aodas; MT Naarah נַעֲרָה), one of the two wives of Ashhur (LXX Saour/Asour), father of Tekoa, in the genealogy of Judah, and mother of Ahuzzam, Hepher, Temeni, and Haahashtari (1 Chr 4:6)."
        ]
    },
    "G9738": {
        "category": "terse_category",
        "lines": [
            "Helah (LXX Thoada, gen. Thoadas in Brenton; Loadas in Swete; MT Helah חֶלְאָה), one of the two wives of Ashhur, father of Tekoa, in the genealogy of Judah, and mother of Zereth, Zohar, and Ethnan (1 Chr 4:7, Swete/Brenton LXX)."
        ]
    },
    "G9747": {
        "category": "terse_category",
        "lines": [
            "Eselom (Rahlfs/Swete Eselon), an LXX-only personal name ('brother of Eselom/Eselon the Kenizzite') appearing in the Judahite genealogy after Tehinnah father of Ir-nahash, with no direct counterpart in MT (1 Chr 4:12)."
        ]
    },
    "G9775": {
        "category": "terse_category",
        "lines": [
            "Rinnah (LXX Phana in Swete/Brenton, transposing/corrupting MT 'Rinnah, Ben-hanan' into 'Ana son of Phana'; Rahlfs reads Rana son of Anan; MT Rinnah רִנָּה), listed among the sons of Shimon in the genealogy of Judah (1 Chr 4:20, Swete/Brenton LXX)."
        ]
    },
    "G9801": {
        "category": "terse_category",
        "lines": [
            "Beth-biri and Shaaraim (LXX oikon Barouseorim / Baroumseorim, fusing Hebrew Beth-biri בֵּית בִּרְאִי and Shaaraim שַׁעֲרַיִם into a single compound place name), towns of the tribe of Simeon until the reign of David (1 Chr 4:31)."
        ]
    },
    "G9810": {
        "category": "terse_category",
        "lines": [
            "Seraiah (LXX Sarau / Saraau; MT Seraiah שְׂרָיָה), son of Asiel and father of Joshibiah (LXX Isabia/Asabia) in the genealogy of Simeon (1 Chr 4:35, Swete/Brenton LXX)."
        ]
    },
    "G9819": {
        "category": "terse_category",
        "lines": [
            "1) Meunites (LXX Minaioi; MT Meunim מְעוּנִים), a nomadic/Arabian people defeated by the Simeonites in the days of Hezekiah (1 Chr 4:41) and defeated and made tributary by King Uzziah of Judah (2 Chr 26:7-8).",
            "2) Naamathite (LXX Minaios, 'king of the Minaeans' / 'the Minaean'; MT ha-Naamathi הַנַּעֲמָתִי), the LXX rendering of the gentilic of Job's friend Zophar (Job 2:11; 11:1; 20:1; 42:9, 17)."
        ]
    },
    "G9827": {
        "category": "terse_category",
        "lines": [
            "Tiglath-pileser (Tiglath-pileser III; LXX Thaglathphallasar / Thaglathphalnasar; MT Tilgath-pilneser תִּלְּגַת פִּלְנְאֶסֶר), king of Assyria, who carried Beerah leader of Reuben and the Transjordanian tribes (Reuben, Gad, and the half-tribe of Manasseh) into exile (1 Chr 5:6, 26)."
        ]
    },
    "G9845": {
        "category": "terse_category",
        "lines": [
            "Naphish (LXX Naphisaioi; MT Naphish נָפִישׁ, cf. Gen 25:15), an Ishmaelite tribe against whom the Transjordanian tribes of Reuben, Gad, and the half-tribe of Manasseh waged war alongside the Hagrites, Jetur, and Nodab (1 Chr 5:19)."
        ]
    },
    "G9846": {
        "category": "terse_category",
        "lines": [
            "Nodabites (LXX Nadabaioi; Hebrew Nôdāb), a Transjordanian nomadic people against whom the tribes of Reuben, Gad, and the half-tribe of Manasseh waged war alongside the Hagrites, Jetur, and Naphish (1 Chr 5:19)."
        ]
    },
    "G9852": {
        "category": "terse_category",
        "lines": [
            "Pul (LXX Phalōch; Hebrew Pûl), king of Assyria (throne name of Tiglath-pileser III), whose spirit the God of Israel stirred up to carry the Reubenites, Gadites, and the half-tribe of Manasseh into exile (1 Chr 5:26; cf. 2 Kgs 15:19)."
        ]
    },
    "G9874": {
        "category": "terse_category",
        "lines": [
            "Zuph (LXX Souph; Hebrew Ṣûp), a Kohathite Levite, son of Elkanah and ancestor of the prophet Samuel and of Heman the temple singer (1 Chr 6:35; LXX/MT 6:20; cf. 1 Sam 1:1)."
        ]
    },
    "G9927": {
        "category": "terse_category",
        "lines": [
            "1) Shallum (LXX Salloum; Hebrew Šallûm), a son of Naphtali (1 Chr 7:13, Brenton; called Shillem in Gen 46:24; Num 26:49).",
            "2) Shallum (LXX Salloum / Saloum), son of Hallohesh (LXX Allōēs / Hēleia) and ruler of half the district of Jerusalem, who together with his daughters repaired a section of Jerusalem's wall (Neh 3:12, Swete/Brenton; LXX 2 Esdr 13:12)."
        ]
    },
    "G9955": {
        "category": "terse_category",
        "lines": [
            "Elishama (LXX Elisamai / Swete Eleimasai; Hebrew ʾĔlîšāmāʿ), an Ephraimite, son of Ammihud, father of Nun, and grandfather of Joshua (1 Chr 7:26, Swete/Brenton; cf. Num 1:10)."
        ]
    },
    "G9956": {
        "category": "terse_category",
        "lines": [
            "1) Nun (LXX Noum; Hebrew Nûn), an Ephraimite, son of Elishama and father of Joshua (1 Chr 7:27).",
            "2) Hanun (LXX Rahlfs Anoum; Hebrew Ḥānûn), sixth son of Zalaph, who repaired a second section of Jerusalem's wall under Nehemiah (Neh 3:30, Rahlfs; cf. G10902)."
        ]
    },
    "G10015": {
        "category": "terse_category",
        "lines": [
            "Elpaal (LXX Alphaal / Swete Alphaad; Hebrew ʾElpaʿal), a Benjaminite clan ancestor, son of Shaharaim by his wife Hushim, and father of Eber (LXX Obed), Misham, and Shemed (LXX Semmer) (1 Chr 8:11-12)."
        ]
    },
    "G10065": {
        "category": "terse_category",
        "lines": [
            "Imri (LXX Brenton Ambraim; Hebrew ʾImrî), a Judahite of the clan of Perez, son of Bani (LXX Bouni) and father of Omri (LXX Amri), ancestor of Uthai who resettled in Jerusalem after the exile (1 Chr 9:4)."
        ]
    },
    "G10077": {
        "category": "terse_category",
        "lines": [
            "Pashhur (LXX Brenton Phaschōr; Hebrew Pašḥûr), a priest, son of Malchijah and father of Jeroham, ancestor of Adaiah who resettled in Jerusalem after the exile (1 Chr 9:12)."
        ]
    },
    "G10080": {
        "category": "terse_category",
        "lines": [
            "Jahzerah (LXX Brenton Ezira; Hebrew Yaḥzērāh), a priest of the house of Immer, son of Meshullam and father of Adiel, ancestor of Maasai who resettled in Jerusalem after the exile (1 Chr 9:12)."
        ]
    },
    "G10094": {
        "category": "terse_category",
        "lines": [
            "Talmon (LXX Telmōn / Talman / Swete Tammam, Telamōn; Hebrew Ṭalmôn), a chief Levitical gatekeeper in Jerusalem (1 Chr 9:17) and eponymous ancestor of a family of temple gatekeepers who returned from the Babylonian exile (Ezra 2:42; Neh 7:45; LXX 2 Esdr 17:45)."
        ]
    },
    "G10096": {
        "category": "terse_category",
        "lines": [
            "Meshelemiah (LXX Masollami / Masalami; Hebrew Mĕšelemyāh), a Korahite Levite, father of Zechariah the gatekeeper at the entrance of the tent of meeting (1 Chr 9:21; cf. 1 Chr 26:1-2)."
        ]
    },
    "G10100": {
        "category": "terse_category",
        "lines": [
            "Kohathite (LXX Kaathitēs; Hebrew Qĕhātî), a descendant of Kohath son of Levi; in 1 Chr 9:32, designation of the Levitical kin (LXX 'Benaiah the Kohathite') charged with preparing the showbread every Sabbath."
        ]
    },
    "G10109": {
        "category": "terse_category",
        "lines": [
            "Hachmoni (LXX Achaman / Achamani; Hebrew Ḥakmônî), father (or clan) of Jashobeam (LXX Iesebaal / Iesebada), chief of David's thirty mighty men who slew three hundred at one time (1 Chr 11:11)."
        ]
    },
    "G10128": {
        "category": "terse_category",
        "lines": [
            "Heled (LXX Chthaod / Rahlfs Cholod; Hebrew Ḥēled), son of Baanah (LXX Nooza) the Netophathite, one of King David's mighty men (1 Chr 11:30; called Heleb in 2 Sam 23:29)."
        ]
    },
    "G10129": {
        "category": "terse_category",
        "lines": [
            "Baanah (LXX Nooza; Hebrew Baʿănāh), a Netophathite, father of Heled (LXX Chthaod / Cholod), one of King David's mighty men (1 Chr 11:30; cf. 2 Sam 23:29)."
        ]
    },
    "G10130": {
        "category": "terse_category",
        "lines": [
            "Ithai (LXX Airi / Rahlfs Aithi; Hebrew ʾÎtay), son of Ribai of Gibeah of Benjamin, one of King David's mighty men (1 Chr 11:31; called Ittai in 2 Sam 23:29)."
        ]
    },
    "G10139": {
        "category": "terse_category",
        "lines": [
            "Gizonite (LXX Gizōnitēs / Rahlfs Gennouni; Hebrew Gîzônî), gentilic designation of Hashem (LXX Asam / Osom), whose sons were among King David's mighty men (1 Chr 11:34)."
        ]
    },
    "G10142": {
        "category": "terse_category",
        "lines": [
            "Ur (LXX Brenton Thyrophar, Swete Sthyr; Hebrew ʾÛr), father of Eliphal (LXX Elphat), one of King David's mighty men (1 Chr 11:35); the Greek form Thyrophar reflects a textual conflation with Hepher from the following verse (1 Chr 11:36)."
        ]
    },
    "G10163": {
        "category": "terse_category",
        "lines": [
            "1) Hotham (LXX Rahlfs Chōtham; Hebrew Ḥôtām), an Asherite, son of Heber and brother of Japhlet, Shomer, and Shua (1 Chr 7:32).",
            "2) Hotham (LXX Brenton Chōtham, Swete Kōthan; Hebrew Ḥôtām), the Aroerite (LXX Arari), father of Shama and Jeiel, two of King David's mighty men (1 Chr 11:44, Swete/Brenton)."
        ]
    },
    "G10175": {
        "category": "terse_category",
        "lines": [
            "Gibeathite (LXX Brenton Gabathitēs, Rahlfs/Swete Gebōthitēs; Hebrew Gibʿātî), an inhabitant of Gibeah in Benjamin; designation of Shemaah (LXX Asma), father of Ahiezer and Joash, Benjaminite warriors who joined David at Ziklag (1 Chr 12:3)."
        ]
    },
    "G10278": {
        "category": "terse_category",
        "lines": [
            "1) Isshiah (LXX Swete Eisia; Hebrew Yiššîyāh), a chief of the tribe of Issachar, son of Izrahiah (1 Chr 7:3).",
            "2) Isshiah (LXX Isia; Hebrew Yiššîyāh), a Kohathite Levite, second son of Uzziel and brother of Micah, and father of Zechariah (1 Chr 23:20; 24:25)."
        ]
    },
    "G10299": {
        "category": "terse_category",
        "lines": [
            "Jeriah (LXX Brenton Ekdiou, Swete Iēdeimou; Hebrew Yĕrîyāhû), firstborn son of Hebron of the Kohathite Levites, named at the head of the Hebronite division alongside his brothers Amariah, Jahaziel, and Jekameam (1 Chr 24:23; cf. 1 Chr 23:19)."
        ]
    },
    "G10339": {
        "category": "terse_category",
        "lines": [
            "Isbakom (LXX Isbakōm), a proper name found only in the Septuagint (with no direct Hebrew counterpart in MT), listed after Elihu and Semachiah among the sons/kinsmen of Shemaiah in the Levitical gatekeeping family of Obed-edom (1 Chr 26:7)."
        ]
    },
    "G10343": {
        "category": "terse_category",
        "lines": [
            "Soaz (LXX Swete/Brenton Sōaz, Rahlfs Iōas), a name appearing only in the Septuagint in the list of Levitical gatekeepers (1 Chr 26:14), arising as a Greek textual rendering of Hebrew יוֹעֵץ ('counselor') describing Shelemiah's son Zechariah."
        ]
    },
    "G10368": {
        "category": "terse_category",
        "lines": [
            "Zechariah (LXX Brenton Zadaiou, Rahlfs/Swete Zabdiou; Hebrew Zĕkaryāhû), father of Iddo (LXX Iaddai), chief officer over the half-tribe of Manasseh in Gilead under King David (1 Chr 27:21)."
        ]
    },
    "G10550": {
        "category": "terse_category",
        "lines": [
            "Joah (LXX Iouach; Hebrew Yôʾāḥ), son of Joahaz and royal recorder under King Josiah, sent with Shaphan and Maaseiah in Josiah's eighteenth year to repair the temple (2 Chr 34:8)."
        ]
    },
    "G10562": {
        "category": "terse_category",
        "lines": [
            "Zechora (LXX Zechōra), named in a Septuagint addition at 2 Chr 36:5 as daughter of Neriah of Ramah and mother of King Jehoiakim of Judah (absent from MT 2 Chr 36:5; parallel to Zebidah daughter of Pedaiah of Rumah in 2 Kgs 23:36)."
        ]
    },
    "G10582": {
        "category": "terse_category",
        "lines": [
            "Pahath-moab (LXX Phaath-mōab / Phaath Mōab; Hebrew Paḥat Môʾāb), ancestor of a major Judean family whose descendants returned from Babylon with Zerubbabel (Ezra 2:6; Neh 7:11) and with Ezra (Ezra 8:4), took part in Ezra's reform (Ezra 10:30), repaired Jerusalem's wall (Neh 3:11, Rahlfs), and sealed Nehemiah's covenant (Neh 10:14; LXX Rahlfs 10:16 / 2 Esdr 20:14)."
        ]
    },
    "G10592": {
        "category": "terse_category",
        "lines": [
            "Bigvai (LXX Brenton Bagoue, Swete Baogei; Hebrew Bigway), ancestor of a family of 2,056 exiles who returned from Babylon with Zerubbabel (Ezra 2:14, Swete/Brenton; cf. G10936)."
        ]
    },
    "G10594": {
        "category": "terse_category",
        "lines": [
            "Bezai (LXX Bassou / Basou; Hebrew Bēṣay), ancestor of a family of 323 exiles who returned from Babylon with Zerubbabel (Ezra 2:17; cf. Neh 7:23)."
        ]
    },
    "G10603": {
        "category": "terse_category",
        "lines": [
            "Nebo (LXX Nabou; Hebrew Nĕbô), a town or family in Judah/Benjamin whose 52 men returned from the Babylonian exile with Zerubbabel (Ezra 2:29) and seven of whose descendants put away their foreign wives during Ezra's reform (Ezra 10:43; cf. Neh 7:33)."
        ]
    },
    "G10612": {
        "category": "terse_category",
        "lines": [
            "Harim (LXX Ērem; Hebrew Ḥārim), ancestor of a priestly family (LXX 1,007; MT 1,017) that returned from the Babylonian exile with Zerubbabel (Ezra 2:39, Rahlfs/Brenton; cf. Neh 7:42)."
        ]
    },
    "G10624": {
        "category": "terse_category",
        "lines": [
            "Lebanah (LXX Labanō; Hebrew Lĕbānāh), ancestor of a family of temple servants (Nethinim) whose descendants returned from the Babylonian exile with Zerubbabel (Ezra 2:45; parallel to Lebana in Neh 7:48, G10962)."
        ]
    },
    "G10634": {
        "category": "terse_category",
        "lines": [
            "Paseah (LXX Phasē / Swete Phison; Hebrew Pāsēaḥ), ancestor of a family of temple servants (Nethinim) whose descendants returned from the Babylonian exile with Zerubbabel (Ezra 2:49; cf. Neh 7:51)."
        ]
    },
    "G10647": {
        "category": "terse_category",
        "lines": [
            "Neziah (LXX Brenton Nasthie, Rahlfs Nasoue, Swete Nasous; Hebrew Nĕṣîaḥ), ancestor of a family of temple servants (Nethinim) whose descendants returned from the Babylonian exile with Zerubbabel (Ezra 2:54; cf. Neh 7:56)."
        ]
    },
    "G10656": {
        "category": "terse_category",
        "lines": [
            "Pochereth (LXX Phacherath / Swete Phasrath; first element of Hebrew Pochereth-hazzebaim, פֹּכֶרֶת הַצְּבָיִים), ancestor of a family of Solomon's servants who returned from the Babylonian exile with Zerubbabel (Ezra 2:57; split in Swete/Brenton into two separate names with G10657 Asebōeim; cf. Neh 7:59)."
        ]
    },
    "G10657": {
        "category": "terse_category",
        "lines": [
            "Hazzebaim (LXX Asebōeim / Swete Asebōein; second element of Hebrew Pochereth-hazzebaim, פֹּכֶרֶת הַצְּבָיִים), treated in Swete and Brenton as a separate ancestral name among the descendants of Solomon's servants who returned from exile with Zerubbabel (Ezra 2:57; cf. G10656; Neh 7:59)."
        ]
    },
    "G10658": {
        "category": "terse_category",
        "lines": [
            "Ami (LXX Hēmei; Hebrew ʾĀmî), ancestor of a family of Solomon's servants who returned from the Babylonian exile with Zerubbabel (Ezra 2:57, Swete/Brenton; called Amon in Neh 7:59, cf. G10988)."
        ]
    },
    "G10660": {
        "category": "terse_category",
        "lines": [
            "Abdeselma (LXX Abdēselma / Swete Asedēselma), Greek transliteration of Hebrew עַבְדֵי שְׁלֹמֹה ('servants of Solomon') treated as a proper name for the guild of Solomon's servants whose descendants returned from exile with the temple servants (Ezra 2:55 Rahlfs; 2:58)."
        ]
    },
    "G10666": {
        "category": "terse_category",
        "lines": [
            "Boua (LXX Boua), a family name appearing only in the Septuagint (absent from MT) between Delaiah and Tobiah among the returning exiles who could not prove their Israelite descent (Ezra 2:60)."
        ]
    },
    "G10669": {
        "category": "terse_category",
        "lines": [
            "Hakkoz (LXX Akkous / Akous; Hebrew Haqqôṣ), ancestor of a priestly family whose descendants returned from the Babylonian exile with Zerubbabel (Ezra 2:61; cf. 1 Chr 24:10; Neh 7:63)."
        ]
    },
    "G10685": {
        "category": "terse_category",
        "lines": [
            "Artaxerxes (LXX Arthasastha / Swete Asarthatha, Arsartha; Hebrew ʾArtaḥšastāʾ), king of Persia (Artaxerxes I Longimanus), who halted the rebuilding of Jerusalem's wall after an adversary letter (Ezra 4:7-8, 11, 23), later commissioned Ezra to return to Jerusalem (Ezra 6:14; 7:1, 7, 11-12, 21; 8:1), and authorized Nehemiah to rebuild Jerusalem's wall (Neh 2:1; 5:14; 13:6)."
        ]
    },
    "G10723": {
        "category": "terse_category",
        "lines": [
            "Shallum (LXX Brenton Seloum; Hebrew Šallûm), son of Zadok and father of Hilkiah, a high priest in the Aaronic genealogy of Ezra the scribe (Ezra 7:2; cf. 1 Chr 6:12-13)."
        ]
    },
    "G10735": {
        "category": "terse_category",
        "lines": [
            "Zattu (LXX Zathoēs; Hebrew Zattûʾ), ancestor of a Judean family of 300 men led by Shecaniah son of Jahaziel who returned from Babylon with Ezra (Ezra 8:5, Rahlfs/Brenton; preserved in LXX and 1 Esd 8:32, omitted in MT; cf. Ezra 2:8)."
        ]
    },
    "G10741": {
        "category": "terse_category",
        "lines": [
            "Bani (LXX Baani; Hebrew Bānî), ancestor of a family of 160 men led by Shelomith son of Josiphiah who returned from Babylon with Ezra (Ezra 8:10, Rahlfs/Brenton; preserved in LXX and 1 Esd 8:36, omitted in MT; cf. Ezra 2:10)."
        ]
    },
    "G10746": {
        "category": "terse_category",
        "lines": [
            "Bigvai (LXX Bagouai / Bagoui / Swete Batousi, Bago; Hebrew Bigway), a leader who returned from the Babylonian exile with Zerubbabel (Ezra 2:2) and ancestor of a family of 70 men (Swete 80) led by Uthai and Zabbud who later went up with Ezra (Ezra 8:14, Swete/Brenton; cf. G10936)."
        ]
    },
    "G10756": {
        "category": "terse_category",
        "lines": [
            "Ahava (LXX Aoue / Swete Thoue; Hebrew ʾAhăwāʾ), a river or canal in Babylonia where Ezra assembled his company, proclaimed a fast to seek God's protection, and set out for Jerusalem on the twelfth day of the first month (Ezra 8:21, 31)."
        ]
    },
    "G10789": {
        "category": "terse_category",
        "lines": [
            "Shimei (LXX Samou; Hebrew Šimʿî), a Levite who agreed to put away his foreign wife during Ezra's reform (Ezra 10:23)."
        ]
    },
    "G10794": {
        "category": "terse_category",
        "lines": [
            "Shallum (LXX Brenton Solmēn, Swete Gellēm; Hebrew Šallûm), a temple gatekeeper who agreed to put away his foreign wife during Ezra's reform (Ezra 10:24, Swete/Brenton)."
        ]
    },
    "G10796": {
        "category": "terse_category",
        "lines": [
            "Uri (LXX Ōdouth / Rahlfs Ōdoue; Hebrew ʾÛrî), a temple gatekeeper who agreed to put away his foreign wife during Ezra's reform (Ezra 10:24)."
        ]
    },
    "G10799": {
        "category": "terse_category",
        "lines": [
            "Mijamin (LXX Meamin / Swete Amamein; Hebrew Mîyāmin), an Israelite of the clan of Parosh who agreed to put away his foreign wife during Ezra's reform (Ezra 10:25)."
        ]
    },
    "G10813": {
        "category": "terse_category",
        "lines": [
            "Adna (LXX Brenton Edne, Rahlfs Edene; Hebrew ʿAdnāʾ), an Israelite of the clan of Pahath-moab who agreed to put away his foreign wife during Ezra's reform (Ezra 10:30, Rahlfs/Brenton)."
        ]
    },
    "G10867": {
        "category": "terse_category",
        "lines": [
            "Meronothite (LXX Brenton Mērōnōthitēs; Hebrew Mērōnōtî), an inhabitant of Meronoth (near Gibeon/Mizpah); designation of Jadon (LXX Euaron), who repaired a section of Jerusalem's wall alongside Melatiah the Gibeonite (Neh 3:7; Brenton 3:6a; cf. 1 Chr 27:30)."
        ]
    },
    "G10878": {
        "category": "terse_category",
        "lines": [
            "Pahath-moab (LXX Brenton Phaat Mōab, Swete Phaabmōab; Hebrew Paḥat Môʾāb), ancestor of Hasshub (LXX Asoub), who together with Malchijah son of Harim repaired a second section of Jerusalem's wall and the Tower of the Ovens (Neh 3:11, Swete/Brenton; LXX 2 Esdr 13:11; cf. G10582)."
        ]
    },
    "G10899": {
        "category": "terse_category",
        "lines": [
            "Palal (LXX Brenton Phalach, Rahlfs/Swete Phalal; Hebrew Pālāl), son of Uzai (LXX Euzai), who repaired a section of Jerusalem's wall opposite the Angle and the upper tower projecting from the king's house (Neh 3:25; LXX 2 Esdr 13:25)."
        ]
    },
    "G10902": {
        "category": "terse_category",
        "lines": [
            "Hanun (LXX Brenton Anōm, Swete Hanoum; Hebrew Ḥānûn), sixth son of Zalaph (LXX Seleph), who repaired a second section of Jerusalem's wall alongside Hananiah son of Shelemiah (Neh 3:30, Swete/Brenton; LXX 2 Esdr 13:30; cf. G9956)."
        ]
    },
    "G10921": {
        "category": "terse_category",
        "lines": [
            "Arah (LXX Ērae; Hebrew ʾĀraḥ), father of Shecaniah, whose daughter married Nehemiah's opponent Tobiah, giving Tobiah sworn allies in Judah (Neh 6:18; LXX 2 Esdr 16:18)."
        ]
    },
    "G10936": {
        "category": "terse_category",
        "lines": [
            "Bigvai (LXX Bagoi / Bago / Swete Batoei, Bagosi; Hebrew Bigway), a leader who returned from exile with Zerubbabel (Neh 7:7, Rahlfs), ancestor of a major returning family (Ezra 2:14, 8:14 Rahlfs; Neh 7:19, 2,067 descendants), and a chief of the people who sealed Nehemiah's covenant (Neh 10:16; LXX Rahlfs 10:18 / 2 Esdr 20:16; cf. G10592, G10746)."
        ]
    },
    "G10938": {
        "category": "terse_category",
        "lines": [
            "Hashum (LXX Ēsam; Hebrew Ḥāšum), ancestor of a family of 328 returning exiles (Neh 7:22; LXX 2 Esdr 17:22), several of whom put away foreign wives under Ezra (Ezra 10:33, Rahlfs/Swete), and a chief of the people who sealed Nehemiah's covenant (Neh 10:18; LXX Rahlfs 10:20 / Brenton 10:19 / 2 Esdr 20:18)."
        ]
    },
    "G10941": {
        "category": "terse_category",
        "lines": [
            "Asen (LXX Brenton Asen), a family of 223 returning exiles added in Brenton's Septuagint text at Neh 7:24 after the sons of Hariph (absent from MT Neh 7:24; a doublet corresponding to the 223 sons of Hashum in Ezra 2:19)."
        ]
    },
    "G10943": {
        "category": "terse_category",
        "lines": [
            "Netophah (LXX Brenton Atōpha, with initial N dropped; Hebrew Nĕṭōpāh), a Judean town near Bethlehem whose 56 men returned from the Babylonian exile with Zerubbabel (Neh 7:26; Brenton 7:27; cf. Ezra 2:22)."
        ]
    },
    "G10954": {
        "category": "terse_category",
        "lines": [
            "Pashhur (LXX Brenton Phaseour, Swete Phasedour; Hebrew Pašḥûr), ancestor of a priestly family of 1,247 men who returned from the Babylonian exile with Zerubbabel (Neh 7:41, Swete/Brenton; LXX 2 Esdr 17:41; cf. Ezra 2:38)."
        ]
    },
    "G10962": {
        "category": "terse_category",
        "lines": [
            "Lebana (LXX Labana; Hebrew Lĕbānāh), ancestor of a family of temple servants (Nethinim) whose descendants returned from the Babylonian exile with Zerubbabel (Neh 7:48; LXX 2 Esdr 17:48; parallel to Lebanah in Ezra 2:45, G10624)."
        ]
    },
    "G10963": {
        "category": "terse_category",
        "lines": [
            "Shalmai (LXX Brenton Selmei, Rahlfs/Swete Salami; Hebrew Šalmay), ancestor of a family of temple servants (Nethinim) whose descendants returned from the Babylonian exile with Zerubbabel (Neh 7:48; LXX 2 Esdr 17:48; called Shamlai in Ezra 2:46)."
        ]
    },
    "G10970": {
        "category": "terse_category",
        "lines": [
            "Meunim (LXX Brenton Meinōn, Rahlfs Meinōm, Swete Meseinōm; Hebrew Mĕʿûnîm), a family of temple servants (Nethinim) whose descendants returned from the Babylonian exile with Zerubbabel (Neh 7:52; LXX 2 Esdr 17:52; cf. Ezra 2:50)."
        ]
    },
    "G10980": {
        "category": "terse_category",
        "lines": [
            "Sophereth (LXX Sapharat / Sapharath; Hebrew Sōperet), ancestor of a family of Solomon's servants whose descendants returned from the Babylonian exile with Zerubbabel (Neh 7:57; LXX 2 Esdr 17:57; called Hassophereth in Ezra 2:55)."
        ]
    },
    "G10982": {
        "category": "terse_category",
        "lines": [
            "Jaala (LXX Swete/Brenton Ielēl, Rahlfs Iealē; Hebrew Yaʿlāʾ), ancestor of a family of Solomon's servants whose descendants returned from the Babylonian exile with Zerubbabel (Neh 7:58; LXX 2 Esdr 17:58; called Jaalah in Ezra 2:56)."
        ]
    },
    "G10988": {
        "category": "terse_category",
        "lines": [
            "Amon (LXX Ēmim / Swete Ēmeim; Hebrew ʾĀmôn), ancestor of a family of Solomon's servants whose descendants returned from the Babylonian exile with Zerubbabel (Neh 7:59; LXX 2 Esdr 17:59; called Ami in Ezra 2:57, cf. G10658)."
        ]
    },
    "G11052": {
        "category": "terse_category",
        "lines": [
            "Ithiel (LXX Brenton Ethiēl, Rahlfs/Swete Aithiēl; Hebrew ʾÎtîʾēl), a Benjaminite, son of Jeshaiah and father of Maaseiah, in the genealogy of Sallu who settled in Jerusalem after the exile (Neh 11:7; LXX 2 Esdr 21:7)."
        ]
    },
    "G11060": {
        "category": "terse_category",
        "lines": [
            "Pelaliah (LXX Brenton Phalalia; Hebrew Pĕlalyāh), a priest of the house of Malchijah, son of Amzi (LXX Amasi) and father of Jeroham, in the genealogy of Adaiah who ministered in the temple at Jerusalem (Neh 11:12)."
        ]
    },
    "G11069": {
        "category": "terse_category",
        "lines": [
            "Meshezabel (LXX Basēza; Hebrew Mĕšêzabʾēl), father of Pethahiah (of the Judahite clan of Zerah), who served at the Persian king's side in all matters concerning the people (Neh 11:24; LXX 2 Esdr 21:24)."
        ]
    },
    "G11097": {
        "category": "terse_category",
        "lines": [
            "Ashdodite woman (LXX Azōtia; Hebrew ʾAšdôdîyôt), a woman of Ashdod (Azotus); in Neh 13:23 (LXX 2 Esdr 23:23), Nehemiah rebuked the Jews who had married women of Ashdod, Ammon, and Moab."
        ]
    },
    "G11565": {
        "category": "terse_category",
        "lines": [
            "Arabian woman (LXX Arabissa), the wife whom Job (identified as Jobab of Edom) married and by whom he fathered a son named Ennon, according to the Septuagint postscript to Job (Job 42:17 / 42:17c; absent from MT)."
        ]
    },
    "G12048": {
        "category": "terse_category",
        "lines": [
            "Ecclesiastes / Qoheleth (LXX Ekklēsiastēs; Hebrew Qōhelet, 'the Preacher' or 'Assembler'), the title and persona of the wise teacher and speaker of the Book of Ecclesiastes, identified as son of David and king over Israel in Jerusalem (Eccl 1:1-2, 12; 7:27; 12:8-10)."
        ]
    },
    "G12477": {
        "category": "terse_category",
        "lines": [
            "1) Igdaliah (LXX Godolias; Hebrew Yigdalyāhû), a 'man of God' and father of Hanan (LXX Ananias), whose sons' temple chamber was where Jeremiah brought the Rechabites (Jer 35:4; LXX 42:4).",
            "2) Gedaliah (LXX Godolias; Hebrew Gĕdalyāhû), son of Ahikam, appointed governor over Judah by Nebuchadnezzar, with whom Nebuzaradan left the remnant of the people along with Jeremiah and Baruch (Jer 43:6, Swete/Brenton; LXX 50:6)."
        ]
    },
    "G12920": {
        "category": "terse_category",
        "lines": [
            "Eobes (LXX Rahlfs/Swete Eōbēs; also read as Sōbēs in some manuscripts), one of eleven towns in the hill country of Judah (near Bethlehem and Tekoa) preserved in a Septuagint addition after Josh 15:59 (Josh 15:59a; absent from MT)."
        ]
    },
    "G12924": {
        "category": "swete_stub",
        "lines": [
            "Daleila (Daleila in Swete; Dalia in Rahlfs), an LXX-only name in the genealogy of Judah (absent from MT), listed alongside the wife of Hodiah (sister of Naham) as the father of Keilah (1 Chr 4:19)."
        ]
    },
    "G12925": {
        "category": "swete_stub",
        "lines": [
            "Semegon (Semegōn in Swete; Semeiōn in Rahlfs), an LXX-only name in the genealogy of Judah (absent from MT), listed as the father of Ioman (1 Chr 4:19)."
        ]
    },
    "G12926": {
        "category": "swete_stub",
        "lines": [
            "Ioman (Iōman), an LXX-only name in the genealogy of Judah (absent from MT), listed as the son of Semegon / Semeion (1 Chr 4:19)."
        ]
    },
    "G12927": {
        "category": "swete_stub",
        "lines": [
            "Hatamei (Hatamei in Swete; Agarmi in Rahlfs), a Greek textual variant in Swete's LXX for 'the Garmite' (MT הַגַּרְמִי), gentilic/patronymic designation associated with Keilah in the genealogy of Judah (1 Chr 4:19)."
        ]
    },
    "G12929": {
        "category": "swete_stub",
        "lines": [
            "Balad (Balad), an LXX-only town name (absent from MT 1 Chr 7:29; possibly corresponding to Ibleam in Josh 17:11) listed with its villages between Taanach and Megiddo along the borders of Manasseh (1 Chr 7:29)."
        ]
    },
    "G12930": {
        "category": "swete_stub",
        "lines": [
            "Amsou (Amsou), an LXX-only name in Swete's text (absent from MT), inserted between Shebuel and Jerimoth among the sons of Heman, the Levitical temple musicians (1 Chr 25:4)."
        ]
    },
    "G12935": {
        "category": "swete_stub",
        "lines": [
            "Hagath (Hagath), an LXX-only place name in Swete's text paired with Hamath in the oracle against Moab, arising from a Greek transliteration/reinterpretation of Hebrew וָחָתָּה ('and is dismayed', following Misgab) (Jer 31:1 LXX; MT Jer 48:1)."
        ]
    },
    "G12946": {
        "category": "rahlfs_stub",
        "lines": [
            "Huppim (Ophimin), a Benjamite listed in the MT as a son of Benjamin and in the LXX as a son of Bela (grandson of Benjamin) among Jacob's descendants who went down to Egypt (Gen 46:21; cf. 1 Chr 7:12, 15)."
        ]
    },
    "G12948": {
        "category": "rahlfs_stub",
        "lines": [
            "Pithom (Pithōm; Swete/Brenton Peithō), one of the fortified store-cities in Egypt built by the enslaved Israelites for Pharaoh alongside Raamses (and in the LXX also On/Heliopolis) (Exod 1:11)."
        ]
    },
    "G12949": {
        "category": "rahlfs_stub",
        "lines": [
            "Ishvi (Iesou; Hebrew יִשְׁוִי), a son of Asher and ancestor of the Ishvite clan (ὁ Ἰεσουί) numbered in the second wilderness census (Num 26:28 LXX; MT Num 26:44)."
        ]
    },
    "G12962": {
        "category": "rahlfs_stub",
        "lines": [
            "Beth-haram (Baitharam), a town in the Jordan valley allotted to the tribe of Gad (Josh 13:27; also called Beth-haran in Num 32:36)."
        ]
    },
    "G12964": {
        "category": "rahlfs_stub",
        "lines": [
            "Shikkeron (Sakcharōna), a town on the northern border of Judah between Ekron and Mount Baalah (Josh 15:11)."
        ]
    },
    "G12965": {
        "category": "rahlfs_stub",
        "lines": [
            "Jabneel (Iabnēl), a town on the northern border of Judah near the Mediterranean coast, west of Mount Baalah (Josh 15:11; cf. Jabneh in 2 Chr 26:6)."
        ]
    },
    "G12966": {
        "category": "rahlfs_stub",
        "lines": [
            "Kibzaim (Kabsaim), a Levitical city in the territory of Ephraim assigned to the Kohathite clans (Josh 21:22)."
        ]
    },
    "G12967": {
        "category": "rahlfs_stub",
        "lines": [
            "Dimnah (Demna), a Levitical city in the territory of Zebulun assigned to the Merarite clans (Josh 21:35)."
        ]
    },
    "G12986": {
        "category": "rahlfs_stub",
        "lines": [
            "Beth-shittah (Baithasetta in Rahlfs Codex A; Bēthseedta in Codex B), a town in the Jordan valley toward which the routed Midianite army fled from Gideon's three hundred men (Judg 7:22)."
        ]
    },
    "G12993": {
        "category": "rahlfs_stub",
        "lines": [
            "Minnith (Semōith in Rahlfs; Hebrew מִנִּית), an Ammonite town marking the extent of Jephthah's victory from Aroer to Minnith, twenty cities, as far as Abel-keramim (Judg 11:33)."
        ]
    },
    "G12995": {
        "category": "rahlfs_stub",
        "lines": [
            "Zaphon (Sephina in Rahlfs Codex A; rendered 'north', εἰς βορρᾶν, in Codex B), a town in Gilead east of the Jordan to which the men of Ephraim crossed to confront Jephthah (Judg 12:1)."
        ]
    },
    "G13009": {
        "category": "rahlfs_stub",
        "lines": [
            "Shaalim (Easakem in Rahlfs; Hebrew שַׁעֲלִים), a district traversed by Saul and his servant while searching for his father Kish's lost donkeys, between the land of Shalishah and the land of Benjamin (1 Sam 9:4)."
        ]
    },
    "G13011": {
        "category": "rahlfs_stub",
        "lines": [
            "Archite (Archi; Hebrew הָאַרְכִּי), gentilic designation of Hushai, David's friend and counselor, from the border district of the Archites between Ephraim and Benjamin (2 Sam 15:32; 16:16; cf. Josh 16:2)."
        ]
    },
    "G13012": {
        "category": "rahlfs_stub",
        "lines": [
            "Ahohite (Sousitēs in Rahlfs, a Greek textual variant corresponding to MT 'son of an Ahohite', בֶּן־אֲחֹחִי), gentilic/patronymic designation of Eleazar, one of David's three chief mighty men (2 Sam 23:9)."
        ]
    },
    "G13013": {
        "category": "rahlfs_stub",
        "lines": [
            "Serran (Serran), a place name in Rahlfs's LXX text where Eleazar stood with David against the Philistines; it corresponds to MT 'when they defied' (בְּחָרְפָם) in 2 Sam 23:9 (cf. Pas-dammim in 1 Chr 11:13)."
        ]
    },
    "G13014": {
        "category": "rahlfs_stub",
        "lines": [
            "Elika (Elika) the Harodite, one of David's Thirty mighty men (2 Sam 23:25)."
        ]
    },
    "G13015": {
        "category": "rahlfs_stub",
        "lines": [
            "Heleb / Heled (Ela in Rahlfs; Hebrew חֵלֶב in 2 Sam 23:29, חֵלֶד in 1 Chr 11:30), son of Baanah the Netophathite, one of David's Thirty mighty men (2 Sam 23:29)."
        ]
    },
    "G13016": {
        "category": "rahlfs_stub",
        "lines": [
            "Jashen (Iasan), ancestor or father in the phrase 'the sons of Jashen' listed among David's Thirty mighty men (2 Sam 23:32; cf. Hashem the Gizonite in 1 Chr 11:34)."
        ]
    },
    "G13017": {
        "category": "rahlfs_stub",
        "lines": [
            "Ahiam (Achian in Rahlfs; Hebrew אֲחִיאָם), son of Sharar (LXX Sarad) the Hararite, one of David's Thirty mighty men (2 Sam 23:33; cf. 1 Chr 11:35)."
        ]
    },
    "G13018": {
        "category": "rahlfs_stub",
        "lines": [
            "Paarai (Pharai) the Arbite (LXX Erchi), one of David's Thirty mighty men (2 Sam 23:35; parallel to Naarai son of Ezbai in 1 Chr 11:37)."
        ]
    },
    "G13019": {
        "category": "rahlfs_stub",
        "lines": [
            "Arbite (Erchi in Rahlfs, a Greek variant for MT הָאַרְבִּי, 'the Arbite' of Arab in Judah), gentilic designation of Paarai, one of David's Thirty mighty men (2 Sam 23:35)."
        ]
    },
    "G13020": {
        "category": "rahlfs_stub",
        "lines": [
            "Abda (Ephra in Rahlfs; Hebrew עַבְדָּא), father of Adoniram, the official in charge of forced labor under King Solomon (1 Kgs 4:6)."
        ]
    },
    "G13021": {
        "category": "rahlfs_stub",
        "lines": [
            "Shaalbim (Bēthalamin in Rahlfs; Hebrew שַׁעַלְבִים), a town in Solomon's second administrative district under Ben-deker (LXX son of Rechab), alongside Makaz, Beth-shemesh, and Elon-beth-hanan (1 Kgs 4:9)."
        ]
    },
    "G13022": {
        "category": "rahlfs_stub",
        "lines": [
            "Arubboth (Bērbēthnema in Rahlfs, an LXX textual form corresponding to MT בָּאֲרֻבּוֹת, 'in Arubboth'), a town in Solomon's third administrative district under Ben-hesed (LXX son of Hesoth) (1 Kgs 4:10)."
        ]
    },
    "G13023": {
        "category": "rahlfs_stub",
        "lines": [
            "Socoh (Lousamēncha in Rahlfs, an LXX transliteration/corruption of MT לוֹ שֹׂכֹה, 'to him belonged Socoh'), a town in Solomon's third administrative district under Ben-hesed (1 Kgs 4:10)."
        ]
    },
    "G13024": {
        "category": "rahlfs_stub",
        "lines": [
            "Land of Hepher (Rēsphara in Rahlfs, an LXX transliteration of MT אֶרֶץ חֵפֶר, 'the land of Hepher'), a territory in Solomon's third administrative district under Ben-hesed (1 Kgs 4:10)."
        ]
    },
    "G13025": {
        "category": "rahlfs_stub",
        "lines": [
            "Baana (Bakcha in Rahlfs; Hebrew בַּעֲנָא), son of Ahilud, governor of Solomon's fifth administrative district encompassing Taanach, Megiddo, and Beth-shean (1 Kgs 4:12)."
        ]
    },
    "G13026": {
        "category": "rahlfs_stub",
        "lines": [
            "Beth-shean (Baisaphoud in Rahlfs, an LXX textual form corresponding to MT מִבֵּית שְׁאָן, 'from Beth-shean'), a town marking the boundary of Baana's administrative district under Solomon, extending to Abel-meholah and beyond Jokmeam (1 Kgs 4:12)."
        ]
    },
    "G13029": {
        "category": "rahlfs_stub",
        "lines": [
            "Zarethan (Sira in Rahlfs; Hebrew צָרְתָן), a town in the Jordan plain between which and Succoth King Solomon cast the bronze furnishings for the temple (1 Kgs 7:33 LXX; MT 1 Kgs 7:46)."
        ]
    },
    "G13035": {
        "category": "rahlfs_stub",
        "lines": [
            "1) Ahlai (Achlai), child (descendant) of Sheshan in the genealogy of Jerahmeel of the tribe of Judah (1 Chr 2:31).",
            "2) Ahlai (Achlia in Rahlfs), father of Zabad, one of David's mighty men (1 Chr 11:41)."
        ]
    },
    "G13036": {
        "category": "rahlfs_stub",
        "lines": [
            "Hammath (Mesēma in Rahlfs; Hebrew חַמַּת), ancestor of the Kenite scribal families living at Jabez and father of the house of Rechab (1 Chr 2:55)."
        ]
    },
    "G13037": {
        "category": "rahlfs_stub",
        "lines": [
            "Recah (Rēpha in Rahlfs; Hebrew רֵכָה), a town or clan in Judah whose 'men of Recah' are listed among the descendants of Eshton (1 Chr 4:12)."
        ]
    },
    "G13038": {
        "category": "rahlfs_stub",
        "lines": [
            "Ameachi (Amēachi), an LXX textual variant in the genealogy of Judah, listed as the first son of Jehallelel (LXX Geseel) in the place of MT Ziph (1 Chr 4:16)."
        ]
    },
    "G13039": {
        "category": "rahlfs_stub",
        "lines": [
            "Ishbah (Mareth in Rahlfs; Hebrew יִשְׁבָּח), father of Eshtemoa in the genealogy of Judah, listed in Rahlfs as a son of Jether (1 Chr 4:17)."
        ]
    },
    "G13040": {
        "category": "rahlfs_stub",
        "lines": [
            "Dalia (Dalia in Rahlfs; Daleila in Swete), an LXX-only name in the genealogy of Judah (absent from MT), listed alongside the wife of Hodiah (sister of Naham) as the father of Keilah (1 Chr 4:19)."
        ]
    },
    "G13041": {
        "category": "rahlfs_stub",
        "lines": [
            "Jeroham (Ēdad in Rahlfs, a Greek textual variant standing in the place of MT Jeroham, יְרֹחָם), father of Elkanah and son of Eliel in the Kohathite Levitical genealogy of Heman the singer (1 Chr 6:34; Hebrew MT 6:19)."
        ]
    },
    "G13042": {
        "category": "rahlfs_stub",
        "lines": [
            "Attan (Attan), an LXX-only priestly city in Judah listed between Ashan and Beth-shemesh (absent from MT 1 Chr 6:59; corresponding to Juttah in the parallel list of Josh 21:16) (1 Chr 6:59; Hebrew MT 6:44)."
        ]
    },
    "G13043": {
        "category": "rahlfs_stub",
        "lines": [
            "Jahmai (Iemou in Rahlfs; Iamai in Brenton; Hebrew יַחְמַי), a son of Tola and clan chief in the tribe of Issachar (1 Chr 7:2)."
        ]
    },
    "G13044": {
        "category": "rahlfs_stub",
        "lines": [
            "Jezer (Issiēr in Rahlfs; Hebrew יֵצֶר), third-listed son of Naphtali (1 Chr 7:13; cf. Gen 46:24)."
        ]
    },
    "G13045": {
        "category": "rahlfs_stub",
        "lines": [
            "Nomee (Nomee), an LXX textual variant standing in the place of the second Tahath (MT תַּחַת), son of Eleadah in the genealogy of Ephraim (1 Chr 7:20)."
        ]
    },
    "G13046": {
        "category": "rahlfs_stub",
        "lines": [
            "Naana (Naana in Rahlfs), a son of Gera and brother of Ahihud in the genealogy of Benjamin, standing in the place of MT Uzza (עֻזָּא) (1 Chr 8:7)."
        ]
    },
    "G13047": {
        "category": "rahlfs_stub",
        "lines": [
            "Hushim (Ōsim in Rahlfs; Ōsin in Brenton), a wife of the Benjamite Shaharaim, whom he sent away along with Baara (LXX Baada) and by whom he fathered Abitub and Elpaal (1 Chr 8:8, 11)."
        ]
    },
    "G13048": {
        "category": "rahlfs_stub",
        "lines": [
            "Uthai (Gōthi in Rahlfs; Gōthei in Swete; Gnōthi in Brenton; Hebrew עוּתַי), son of Ammihud, a descendant of Perez of the tribe of Judah who settled in Jerusalem after the exile (1 Chr 9:4)."
        ]
    },
    "G13049": {
        "category": "rahlfs_stub",
        "lines": [
            "Ira (Ōrai in Rahlfs/Swete; Ōra in Brenton; Hebrew עִירָא), son of Ikkesh the Tekoite, one of David's Thirty mighty men (1 Chr 11:28; cf. 2 Sam 23:26)."
        ]
    },
    "G13050": {
        "category": "rahlfs_stub",
        "lines": [
            "Hepher (Ophar in Rahlfs; Hebrew חֵפֶר) the Mecherathite, one of David's mighty men (1 Chr 11:36)."
        ]
    },
    "G13052": {
        "category": "rahlfs_stub",
        "lines": [
            "Beno (Bonni in Rahlfs; Hebrew בְּנוֹ), a Levite of the sons of Merari listed with Jaaziah (LXX Ozia) in the divisions of the Levites (1 Chr 24:26)."
        ]
    },
    "G13053": {
        "category": "rahlfs_stub",
        "lines": [
            "Obil (Ōbil) the Ishmaelite, the official appointed by King David to oversee his camels (1 Chr 27:30)."
        ]
    },
    "G13054": {
        "category": "rahlfs_stub",
        "lines": [
            "Ijon (Iōn in Rahlfs; Iō in Swete; Aiōn in Brenton; Hebrew עִיּוֹן), a northern Israelite city in Naphtali conquered by the commanders of Ben-hadad of Aram at the request of King Asa of Judah (2 Chr 16:4; cf. 1 Kgs 15:20)."
        ]
    },
    "G13056": {
        "category": "rahlfs_stub",
        "lines": [
            "Gederoth (Gadērōth), a town in the Shephelah (lowland) of Judah captured by the Philistines during the reign of King Ahaz (2 Chr 28:18; cf. Josh 15:41)."
        ]
    },
    "G13058": {
        "category": "rahlfs_stub",
        "lines": [
            "Keros (Kēraos in Rahlfs; Hebrew קֵרוֹס), ancestor of a family of temple servants (Nethinim) whose descendants returned from Babylon with Zerubbabel (Ezra 2:44; cf. Neh 7:47)."
        ]
    },
    "G13059": {
        "category": "rahlfs_stub",
        "lines": [
            "Elamites (Ēlamaioi), the people of Elam (linked in the text with the people of Susa) who had been resettled in Samaria and joined in sending a letter to King Artaxerxes opposing the rebuilding of Jerusalem (Ezra 4:9)."
        ]
    },
    "G13061": {
        "category": "rahlfs_stub",
        "lines": [
            "Zabad (Sedem in Rahlfs, a Greek variant for MT Zabad, זָבָד), one of the sons of Nebo who had married a foreign wife and agreed to put her away during Ezra's reform (Ezra 10:43)."
        ]
    },
    "G13062": {
        "category": "rahlfs_stub",
        "lines": [
            "Raamiah (Daemia in Rahlfs; Hebrew רַעַמְיָה), one of the twelve leaders of the returning exiles who came back from Babylon with Zerubbabel (Neh 7:7; parallel to Reelaiah in Ezra 2:2)."
        ]
    },
    "G13063": {
        "category": "rahlfs_stub",
        "lines": [
            "Zechariah (Thēzia in Rahlfs, a Greek variant standing in the place of MT Zechariah, זְכַרְיָה), father of Joiarib and son of the Shilonite in the Judahite genealogy of Maaseiah who dwelt in Jerusalem (Neh 11:5)."
        ]
    },
    "G13064": {
        "category": "rahlfs_stub",
        "lines": [
            "Meraiah (Maraia), head of the priestly house of Seraiah in the days of the high priest Joiakim (Neh 12:12)."
        ]
    },
    "G13065": {
        "category": "rahlfs_stub",
        "lines": [
            "Ezer (Ezour in Rahlfs; Hebrew עֶזֶר), one of the priests who participated in the joyful dedication of the rebuilt wall of Jerusalem (Neh 12:42)."
        ]
    },
    "G13087": {
        "category": "rahlfs_stub",
        "lines": [
            "Kir-hareseth (Deseth in Rahlfs, reflecting the latter element of Hebrew קִיר־חֲרֶשֶׂת), a fortified Moabite city lamented in Isaiah's oracle against Moab (Isa 16:7)."
        ]
    },
    "G13088": {
        "category": "rahlfs_stub",
        "lines": [
            "Carchemish (Charchamis), the major ancient city on the Euphrates River where King Nebuchadnezzar of Babylon defeated Pharaoh Neco of Egypt in the fourth year of Jehoiakim (Jer 26:2 LXX; MT Jer 46:2)."
        ]
    },
    "G13089": {
        "category": "rahlfs_stub",
        "lines": [
            "Saon-esbi-emoed (Saōnesbiemōēd), a Greek transliteration of the Hebrew taunting nickname given to Pharaoh Neco of Egypt, שָׁאוֹן הֶעֱבִיר הַמּוֹעֵד ('Noise, he has let the appointed time pass by') (Jer 26:17 LXX; MT Jer 46:17)."
        ]
    },
    "G13091": {
        "category": "rahlfs_stub",
        "lines": [
            "Luhith (Alaōth in Rahlfs, transliterating Hebrew הַלּוּחִית / מַעֲלֵה הַלֻּחִית, 'the ascent of Luhith'), a hillside town or ascent in Moab mentioned in the oracle against Moab (Jer 31:5 LXX; MT Jer 48:5)."
        ]
    },
    "G13093": {
        "category": "rahlfs_stub",
        "lines": [
            "Eglath-shelishiyah (Aglathsalisia; Hebrew עֶגְלַת שְׁלִשִׁיָּה, lit. 'a three-year-old heifer'), a Moabite place name listed with Zoar and Horonaim in the oracle against Moab (Jer 31:34 LXX; MT Jer 48:34; cf. Isa 15:5)."
        ]
    },
    "G13095": {
        "category": "rahlfs_stub",
        "lines": [
            "Nergal-sharezer (Nagargasnaser in Rahlfs; Hebrew נֵרְגַּל שַׂרְאֶצֶר), a high-ranking Babylonian official bearing the title Rab-mag who sat in the Middle Gate of Jerusalem after its capture by Nebuchadnezzar (Jer 46:3 LXX; MT Jer 39:3)."
        ]
    },
    "G13096": {
        "category": "rahlfs_stub",
        "lines": [
            "Rab-mag (Rabamag; Hebrew רַב־מָג, Akkadian rab mugi), a high Babylonian court/military official title borne by Nergal-sharezer among the Babylonian princes at the capture of Jerusalem (Jer 46:3 LXX; MT Jer 39:3)."
        ]
    },
    "G13104": {
        "category": "rahlfs_stub",
        "lines": [
            "Byblians / men of Byblos (Byblioi, rendering Hebrew גְּבַל, Gebal), the elders and skilled men of the Phoenician coastal city of Byblos (Gebal), noted in Ezekiel's lament over Tyre as the caulkers and counselors of Tyre's fleet (Ezek 27:9)."
        ]
    },
    "G13115": {
        "category": "rahlfs_stub",
        "lines": [
            "In Chaldean / in the Aramaic language (Chaldaisti, adverb in -ιστί), used in the Old Greek (Rahlfs LXX) text of Daniel in reference to Daniel's Babylonian name Belteshazzar (Dan 2:26 LXX)."
        ]
    },
    "G13128": {
        "category": "rahlfs_stub",
        "lines": [
            "Xerxes (Xerxēs, corresponding to MT Ahasuerus, אֲחַשְׁוֵרוֹשׁ), named in the Old Greek (Rahlfs LXX) text of Daniel as the father of Darius the Mede (Dan 9:1 LXX; Theodotion reads Ἀσουήρου)."
        ]
    },
    "G13129": {
        "category": "rahlfs_stub",
        "lines": [
            "Median (Mēdikē, feminine adjective from Μηδικός), used in the Old Greek (Rahlfs LXX) text of Daniel in reference to the Median lineage or kingdom of Darius (Dan 9:1 LXX)."
        ]
    },
    "G13142": {
        "category": "rahlfs_stub",
        "lines": [
            "Jeush (Iais in Rahlfs; Ias in Brenton; Hebrew יְעוּשׁ), second son of Eshek (LXX Asel) and brother of Ulam and Eliphelet in the Benjamite genealogy of Saul (1 Chr 8:39)."
        ]
    },
    "G13143": {
        "category": "rahlfs_stub",
        "lines": [
            "Uzza (Ousa), ancestor of a family of temple servants (Nethinim) whose descendants returned from Babylon with Zerubbabel (Ezra 2:49; cf. Neh 7:51)."
        ]
    },
    "G13150": {
        "category": "terse_category",
        "lines": [
            "Aalar, named together with Charaathalan as leader of a group of returning exiles from Thermeleth and Thelersas who could not prove their Israelite lineage (1 Esd 5:36; parallel to the place name Immer in Ezra 2:59)."
        ]
    },
    "G13286": {
        "category": "terse_category",
        "lines": [
            "Ammonite (LXX Ammanitēs), a member of the people of Ammon; in Jdt 14:5, designation of Achior, leader of the Ammonites, whom Judith summoned to view and identify the severed head of Holofernes."
        ]
    },
    "G13287": {
        "category": "terse_category",
        "lines": [
            "Ammidioi (LXX Ammidaioi), a clan or local community counted together with the Chadiasai as 422 returning exiles in the register of those who came up with Zerubbabel (1 Esd 5:20; no direct counterpart in Ezra 2 or Neh 7)."
        ]
    },
    "G13432": {
        "category": "terse_category",
        "lines": [
            "1) Apollonius (1 Macc 3:10-12), a Seleucid commander who gathered a large force from Samaria against Israel and was slain by Judas Maccabaeus, who took his sword for lifelong use in battle.",
            "2) Apollonius (1 Macc 10:69-79), governor of Coele-Syria appointed by Demetrius II, who encamped at Jamnia and challenged Jonathan Maccabaeus, and was defeated by Jonathan and Simon at Joppa and Azotus.",
            "3) Apollonius son of Thraseas (2 Macc 3:5, 7; 4:4), governor of Coele-Syria and Phoenicia under Seleucus IV, to whom Simon reported the Jerusalem temple treasury; in 4 Macc 4:2-13, governor of Syria, Phoenicia, and Cilicia who attempted to seize the temple funds and collapsed before angelic horsemen.",
            "4) Apollonius son of Menestheus (2 Macc 4:21), an envoy sent by Antiochus IV Epiphanes to Egypt for the enthronement of Ptolemy VI Philometor.",
            "5) Apollonius (2 Macc 5:24), commander of the Mysian mercenaries sent by Antiochus IV with 22,000 men to massacre the adult men of Jerusalem and enslave the women and boys.",
            "6) Apollonius son of Gennaeus (2 Macc 12:2), a local Seleucid governor who harassed the Jews and refused to let them live in peace."
        ]
    },
    "G13928": {
        "category": "terse_category",
        "lines": [
            "Elymaean (LXX Elymaios), an inhabitant of Elymais (Elam); in Jdt 1:6, the people ruled by King Arioch who gathered on the plain against the sons of Chelod."
        ]
    },
    "G14125": {
        "category": "terse_category",
        "lines": [
            "Heshbonite (LXX Esebōneitēs), an inhabitant of Heshbon in Transjordan; in Achior's historical summary, the Israelites settled in the land of the Amorites and destroyed all the Heshbonites before crossing the Jordan (Jdt 5:15)."
        ]
    },
    "G14261": {
        "category": "terse_category",
        "lines": [
            "Thracian (LXX Thrax), a native of Thrace; in 2 Macc 12:35, a Thracian horseman who struck off the arm of Dositheus when Dositheus seized the Seleucid general Gorgias, allowing Gorgias to escape to Marisa."
        ]
    },
    "G14278": {
        "category": "terse_category",
        "lines": [
            "Jamnite (LXX Iamnitēs), an inhabitant of Jamnia (Jabneh); in 2 Macc 12:9, Judas Maccabaeus attacked the Jamnites by night and burned their harbor and fleet, the glow being visible 240 stadia away in Jerusalem."
        ]
    },
    "G14310": {
        "category": "terse_category",
        "lines": [
            "Indian (LXX Indos), a native of India, used specifically of the mahout or war-elephant driver; in 1 Macc 6:37, each Seleucid war elephant carried a wooden fighting tower together with its Indian driver."
        ]
    },
    "G14313": {
        "category": "terse_category",
        "lines": [
            "Joppite (LXX Ioppitēs), an inhabitant of Joppa; in 2 Macc 12:3, 7, the Joppites treacherously drowned at least two hundred local Jews at sea, prompting Judas Maccabaeus to attack them in reprisal."
        ]
    },
    "G14686": {
        "category": "terse_category",
        "lines": [
            "Nabataean (LXX Nabataios), a member of the Arab people of Nabataea east and south of the Dead Sea; in 1 Macc 9:35, Jonathan Maccabaeus sent his brother John to ask the Nabataeans, who were their friends, to store their baggage."
        ]
    },
    "G15442": {
        "category": "terse_category",
        "lines": [
            "Phrygian (LXX Phryx), a native of Phrygia in Asia Minor; in 2 Macc 5:22, designation of Philip, whom Antiochus IV Epiphanes left as governor in Jerusalem, described as more barbarous in character than the king who appointed him."
        ]
    }
}


def find_source_zip() -> str:
    zips = sorted(glob.glob("GBL-EPV_*.dct.zip"))
    zips = [z for z in zips if os.path.basename(z) != OUT_ZIP]
    if not zips:
        raise FileNotFoundError("No source GBL-EPV_*.dct.zip found")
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

        # Update config version/timestamp metadata if present
        cur.execute("UPDATE config SET value = ? WHERE name = 'version.date'", (OUT_TAG[:10],))

        log_rows: list[dict[str, str]] = []
        updated = 0

        for strong, spec in REPLACE_DEF.items():
            row = cur.execute(
                "SELECT t.id, c.data FROM topics t JOIN content c ON c.topic_id = t.id WHERE t.subject = ?",
                (strong,),
            ).fetchone()
            assert row is not None, f"Topic not found: {strong}"
            tid, raw = row
            is_bytes = isinstance(raw, bytes)
            orig_rtf = raw.decode("utf-8") if is_bytes else raw

            hw, pos, old_def, verses = extract_meta(orig_rtf)
            lines = spec["lines"]
            new_rtf = apply_entry_update(strong, orig_rtf, lines)

            stored = new_rtf.encode("utf-8") if is_bytes else new_rtf
            cur.execute("UPDATE content SET data = ? WHERE topic_id = ?", (stored, tid))
            updated += 1

            log_rows.append({
                "strong": strong,
                "headword": hw,
                "pos": pos,
                "category": CATEGORY_LABELS[spec["category"]],
                "verses": verses,
                "old_definition": old_def,
                "new_definition": " ".join(lines),
            })

        conn.commit()
        ic = cur.execute("PRAGMA integrity_check;").fetchall()
        assert ic == [("ok",)], f"SQLite integrity_check failed: {ic}"
        conn.close()

        print(f"Updated {updated} entries; PRAGMA integrity_check = ok")

        with zipfile.ZipFile(OUT_ZIP, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            zf.write(out_twm_path, arcname=OUT_TWM)
        print(f"Wrote {OUT_ZIP} ({os.path.getsize(OUT_ZIP):,} bytes)")

    CSV_OUT.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["strong", "headword", "pos", "category", "verses", "old_definition", "new_definition"]
    with open(CSV_OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(log_rows)
    print(f"Wrote {CSV_OUT} ({len(log_rows)} rows)")

    write_excel(log_rows, XLSX_OUT)
    print(f"Wrote {XLSX_OUT}")


if __name__ == "__main__":
    main()
