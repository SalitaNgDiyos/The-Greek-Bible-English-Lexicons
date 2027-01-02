# The Greek Bible English Lexicons (`TGBEL` / `GBL-EPV`) — Agent & Contributor Workflow

- **Repository:** `SalitaNgDiyos/The-Greek-Bible-English-Lexicons` (`main` branch)
- **Module Identity:** `GBL-EPV` — *Greek Bible Lexicon - Various Authors* (theWord module id `jb51`)
- **Packaged Filename Convention:** `TGBEL_YYYY-MM-DD_HHMM.dct.zip` (containing `TGBEL_YYYY-MM-DD_HHMM.dct.twm`, local time)
- **Companion Repos:** `SalitaNgDiyos/LXX-Strongs-and-Morph-Codes` (`LXX Brenton+`, `SweteLXX+`, `LXX Rahlfs+`) and `OT-Deuterocanon-Apocrypha` (Deuterocanon USFM)
- **License:** `AGPL-3.0-or-later` for build & audit scripts (`tools/`)

## 1. Request-Batching TODO Rule (Strict)
- Record every requested entry fix, audit task, or feature into a numbered TODO list (`#1`, `#2`, `#3`, ...) first.
- Do **not** edit files, rebuild `TGBEL_*.dct.zip`, or commit until the maintainer explicitly says **"Build"**.
- Reset TODO numbering back to `#1` after each release.

## 2. GitHub Privacy & Attribution Rule (Strict)
- **Never** put the maintainer's real/full name anywhere in GitHub (commits, patches, docs, `AGENTS.md`, `README.md`, `RELEASE_NOTES.md`, or code comments).
- Commit strictly as:
  `Teofilo <46296587+SalitaNgDiyos@users.noreply.github.com>`
- Never include assistant names, model names, or `Co-Authored-By:` trailers in commits, code comments, or release notes.

## 3. Verify Every `G`-Number in Primary LXX / NT Texts
- Never guess which person, place, or sense a `G`-number refers to from memory.
- Inspect actual tagged verses in `LXX Rahlfs+`, `SweteLXX+`, and `LXX Brenton+` (`SalitaNgDiyos/LXX-Strongs-and-Morph-Codes`) when auditing homonyms (person vs. place cues), multi-book proper names, or stubs.
- Check all recurring defect classes: merged-Hebrew person/place homonyms, single-book definitions on multi-book entries, generic stubs, and inaccurate `Part of Speech:` tags.

## 4. Self-Contained Patch Scripts & RTF / SQLite Safety
- Never mutate the original `.dct.twm` in place without a reproducible script; author a standalone Python script (`tools/apply_<short_topic>.py`) that reads the latest `TGBEL_*.dct.zip` and outputs a new timestamped `TGBEL_YYYY-MM-DD_HHMM.dct.zip` (containing `TGBEL_YYYY-MM-DD_HHMM.dct.twm`, local time).
- Preserve all existing scholarly sections (`LSJ Definition:`, `BDB Definition:`, `Thayer Definition:`, `ISBE Definition:`, `OT (LXX) Occurrences:`, `Deuterocanon` notes) when inserting or updating a `Definition:` block.
- Use standard `GBL-EPV` RTF formatting (`\pard\sb0\sa120\li0\fi0` header + `\pard\sb0\sa120\li360\fi-360` hanging-indent paragraphs, `\uNNN ` for non-ASCII).
- **Critical RTF Gotcha:** Some upstream BDB blocks have a non-zero initial brace depth. Always assert `brace_depth(new) == brace_depth(orig)` rather than `== 0`, and verify `PRAGMA integrity_check == 'ok'` before zipping.
- Write an itemized CSV record in `change-logs/` for every batch of entry changes.

## 5. Attribution, Appendix & Cross-Repo Sync
- **Always** update `Appendix – Notes on this edition` (`tid=24331`) inside the `.dct.twm` file on every release: bump the `revised <date>` header line and append a dated changelog entry summarizing the release.
- Keep `config.about`, `Appendix` (`tid=24331`), and `README.md` synchronized whenever entry ranges, credits, or licensing notes change.
- Note when any `G`-number renumbering or headword split also requires retagging companion LXX `.ot` modules (`SalitaNgDiyos/LXX-Strongs-and-Morph-Codes`) or Deuterocanon USFM files (`OT-Deuterocanon-Apocrypha`).

## 6. Release Sequence, Hygiene & GitHub Actions Verification
1. Author & test `tools/apply_<short_topic>.py` against the latest `TGBEL_*.dct.zip`, outputting `TGBEL_YYYY-MM-DD_HHMM.dct.zip` (with `TGBEL_YYYY-MM-DD_HHMM.dct.twm` inside) and updating `Appendix – Notes on this edition` (`tid=24331`).
2. Verify `brace_depth(new) == brace_depth(orig)` on all modified entries (including `tid=24331`), `PRAGMA integrity_check == 'ok'`, and run `python3 tools/audit_lexicon.py <extracted.dct.twm>`.
3. Write the itemized CSV change log in `change-logs/` and update `RELEASE_NOTES.md` and `README.md`.
4. Remove the superseded `TGBEL_*.dct.zip` (or legacy `GBL-EPV_*.dct.zip`) so only the newest archive remains on `main`.
5. Commit as `Teofilo <46296587+SalitaNgDiyos@users.noreply.github.com>`, push to `main`, and verify `.github/workflows/release.yml` (**Release dictionary**) succeeds.
6. **Release Retention Rule:** Once the new `TGBEL_YYYY-MM-DD_HHMM` GitHub Release is verified live, delete all deprecated/superseded GitHub Releases and their Git tags so only the latest release remains on GitHub.
7. Reset the batched TODO list back to `#1`.
