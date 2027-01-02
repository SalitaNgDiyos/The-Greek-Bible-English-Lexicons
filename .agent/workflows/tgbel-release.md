---
description: Release sequence for The Greek Bible English Lexicons (TGBEL / GBL-EPV)
---
# TGBEL / GBL-EPV Release Workflow

Only execute this workflow after the user explicitly says **"Build"**.

1. **Author & test patch script**
   - Create a standalone, reproducible Python script `tools/apply_<short_topic>.py` (`AGPL-3.0-or-later`) that reads the latest `TGBEL_*.dct.zip` and outputs a new timestamped `TGBEL_YYYY-MM-DD_HHMM.dct.zip` (containing `TGBEL_YYYY-MM-DD_HHMM.dct.twm`, local time).
   - Always update `Appendix – Notes on this edition` (`tid=24331`) inside the `.dct.twm` (bump the `revised <date>` header line and append a dated changelog entry for the release).
   - Preserve all existing scholarly sections (`LSJ Definition:`, `BDB Definition:`, `Thayer Definition:`, `ISBE Definition:`, `OT (LXX) Occurrences:`, `Deuterocanon` notes).
   - Use standard `GBL-EPV` RTF formatting (`\pard\sb0\sa120\li0\fi0` header + `\pard\sb0\sa120\li360\fi-360` hanging-indent paragraphs, `\uNNN ` for non-ASCII).

2. **Verify RTF brace balance, SQLite integrity & lexicon audit**
   - Assert `brace_depth(new) == brace_depth(orig)` for every modified entry (including `Appendix` `tid=24331`; do not assume initial depth `== 0`).
   - Run `PRAGMA integrity_check` and confirm `ok` before zipping.
   - Run `python3 tools/audit_lexicon.py <extracted.dct.twm>` and verify no regressions in integrity, `(TWOT)`, Gill markers, plain `Definition:` labels, or source parity.

3. **Log changes & synchronize documentation**
   - Write an itemized CSV record of all entry changes in `change-logs/`.
   - Keep `config.about`, `Appendix` (`tid=24331`), and `README.md` synchronized (including entry ranges, credits, or licensing notes if changed).
   - Update `RELEASE_NOTES.md` (no real/full maintainer name, no AI/model mentions).
   - Note any follow-up retagging needed in `SalitaNgDiyos/LXX-Strongs-and-Morph-Codes` or `OT-Deuterocanon-Apocrypha`.

4. **Replace archive & commit**
   - Remove the superseded `TGBEL_*.dct.zip` so only the newest archive remains on `main`.
   - Verify local Git identity is strictly `Teofilo <46296587+SalitaNgDiyos@users.noreply.github.com>`.
   - Commit (no `Co-Authored-By:` or AI trailers) and push to `main`.

5. **Verify GitHub Release & clean up deprecated releases**
   - Confirm `.github/workflows/release.yml` (**Release dictionary**) succeeds and verify the live GitHub Release attaches the new `TGBEL_YYYY-MM-DD_HHMM.dct.zip`.
   - Delete all deprecated/superseded GitHub Releases and their Git tags so only the latest release remains on GitHub.
   - Reset the batched TODO list back to `#1`.
