#!/usr/bin/env python

# Copyright (c) 2026 Aarre Laakso <aarre.laakso@gmail.com>
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
#
# This program is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
# GNU General Public License for more details.
#
# You should have received a copy of the GNU General Public License
# along with this program. If not, see <https://www.gnu.org/licenses/>.

"""
Automate Microsoft Word to title-case headings using Chicago rules.

This script mirrors the behavior of the VBA macro in title-case-headings.bas:
- Detect headings via built-in Heading styles, outline levels, or "heading" in style name.
- Start at the current cursor position and go to the end (default).
- Interactive review with Yes/No/Cancel prompts.

Requires: pywin32 (win32com, win32api)
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field

import win32api
import win32con
import win32com.client as win32


# ============================================================
# USER SETTINGS
# ============================================================

ACRONYMS_ALLCAPS = {
    "EBRD", "IDB", "FAO", "WFP", "IFAD", "UNDP", "UNICEF", "UNCTAD", "WDI",
    "WITS", "CARICOM", "CARDI", "IICA", "OECD", "EU", "USA", "UK", "GDP",
    "LAC", "BESS", "EV", "WTO",
}

ABBREV_MIXEDCASE = {"AfDB", "CoRE", "NaCl"}

LOWER_CAMEL_KEEP = {"eBay", "iPhone", "iPad", "iOS", "macOS", "iCloud", "GitHub"}

GENUS_ALLOWLIST = {"Acer", "Canis", "Escherichia", "Felis", "Panthera"}

DEBUG_PRINT_DIFFS = False


# ============================================================
# HEADING REVIEW FLOW
# ============================================================


class StopReview(Exception):
    """Raised to stop interactive review early."""


def get_start_paragraph_index_from_selection(doc) -> int:
    try:
        pos = doc.Application.Selection.Range.Start
        n = doc.Range(0, pos).Paragraphs.Count
        if n < 1:
            return 1
        if n > doc.Paragraphs.Count:
            return doc.Paragraphs.Count
        return n
    except Exception:
        return 1


def review_one_heading_ask_apply(p, heading_number: int) -> bool:
    rng = p.Range.Duplicate
    if rng.End > rng.Start and (rng.Text.endswith("\r") or rng.Text.endswith("\x0d")):
        rng.End -= 1
    if len(rng.Text) == 0:
        return False

    original = rng.Text
    desired = build_desired_heading_text_regex(original)

    if DEBUG_PRINT_DIFFS and desired != original:
        print(f"ORIGINAL: {original}")
        print(f"DESIRED : {desired}")

    rng.Select()

    try:
        style_name = p.Range.Style.NameLocal
    except Exception:
        style_name = "(unknown style)"

    if desired == original:
        resp = win32api.MessageBox(
            0,
            f"Heading {heading_number} ({style_name}) appears OK:\r\n\r\n"
            f"{original}\r\n\r\n"
            "OK = next heading\r\n"
            "Cancel = stop",
            "Title Case Review",
            win32con.MB_OKCANCEL | win32con.MB_ICONINFORMATION,
        )
        if resp == win32con.IDCANCEL:
            raise StopReview()
        return False

    resp = win32api.MessageBox(
        0,
        f"Heading {heading_number} ({style_name}) proposed change:\r\n\r\n"
        f"CURRENT:  {original}\r\n\r\n"
        f"PROPOSED: {desired}\r\n\r\n"
        "Yes = apply change\r\n"
        "No  = skip\r\n"
        "Cancel = stop",
        "Title Case Review — Apply?",
        win32con.MB_YESNOCANCEL | win32con.MB_ICONEXCLAMATION,
    )
    if resp == win32con.IDCANCEL:
        raise StopReview()
    if resp == win32con.IDYES:
        rng.Text = desired
        return True
    return False


# ============================================================
# HEADING DETECTION
# ============================================================


def is_heading_paragraph(p, doc) -> bool:
    if is_built_in_heading_style(p, doc):
        return True
    try:
        ol = p.OutlineLevel
        if constants().wdOutlineLevel1 <= ol <= constants().wdOutlineLevel9:
            return True
    except Exception:
        pass
    try:
        if "heading" in p.Range.Style.NameLocal.lower():
            return True
    except Exception:
        pass
    return False


def is_built_in_heading_style(p, doc) -> bool:
    try:
        st = p.Range.Style
        for lvl in range(1, 10):
            try:
                if st == doc.Styles(getattr(constants(), f"wdStyleHeading{lvl}")):
                    return True
            except Exception:
                continue
    except Exception:
        return False
    return False


def constants():
    return win32.constants


# ============================================================
# TITLE CASE LOGIC
# ============================================================


TOKEN_RE = re.compile(r"[A-Za-z0-9À-ÖØ-öø-ÿ'’‘'\-–—]+")


def build_desired_heading_text_regex(s_in: str) -> str:
    s = normalize_mojibake_safe(s_in)
    matches = list(TOKEN_RE.finditer(s))
    if not matches:
        return s

    total_words = len(matches)
    out = []
    last_pos = 0
    word_index = 0
    prev_word = ""

    for m in matches:
        start = m.start()
        end = m.end()
        delim = s[last_pos:start]
        out.append(delim)

        word_index += 1
        w = s[start:end]

        # If possessive/plural got split into delimiter + "s", force lowercase s.
        if w in {"s", "S"} and delim:
            if is_apostrophe_like(delim[-1]):
                out.append("s")
                prev_word = w
                last_pos = end
                continue

        out.append(chicago_desired_word(w, word_index, total_words, prev_word))
        prev_word = w
        last_pos = end

    out.append(s[last_pos:])
    return "".join(out)


def normalize_mojibake_safe(s: str) -> str:
    if "â€" not in s and "Ã" not in s:
        return s
    t = s
    t = t.replace("â€”", "—").replace("â€“", "–").replace("â€˜", "‘").replace("â€™", "’")
    t = t.replace("â€œ", "“").replace("â€?", "”").replace("â€¦", "…")
    t = t.replace("Ã£", "ã").replace("Ã¡", "á").replace("Ã¢", "â").replace("Ã¤", "ä")
    t = t.replace("Ã©", "é").replace("Ã¨", "è").replace("Ãª", "ê").replace("Ã«", "ë")
    t = t.replace("Ã­", "í").replace("Ã¬", "ì").replace("Ã®", "î").replace("Ã¯", "ï")
    t = t.replace("Ã³", "ó").replace("Ã²", "ò").replace("Ã´", "ô").replace("Ã¶", "ö")
    t = t.replace("Ãº", "ú").replace("Ã¹", "ù").replace("Ã»", "û").replace("Ã¼", "ü")
    t = t.replace("Ã±", "ñ").replace("Ã§", "ç")
    t = t.replace("Ã‰", "É").replace("Ã“", "Ó").replace("Ãš", "Ú").replace("Ã„", "Ä")
    t = t.replace("Ã–", "Ö").replace("Ãœ", "Ü").replace("Ã‘", "Ñ").replace("Ã‡", "Ç")
    return t


def chicago_desired_word(w: str, idx: int, total_words: int, prev_word: str) -> str:
    lw = w.lower()

    if is_lower_camel_exception(w):
        return w

    canon_mixed = canonical_mixed_abbrev(w)
    if canon_mixed:
        return canon_mixed

    if "." in w:
        return w

    canon_acr = canonical_all_caps_acronym(w)
    if canon_acr:
        return canon_acr

    if looks_like_chemical_formula(w):
        return w

    if "-" in w or "—" in w or "–" in w:
        return title_case_compound_token(w, idx, total_words)

    if is_genus_token(prev_word) and w == w.lower():
        return lw

    if idx == 1 or idx == total_words:
        return cap_first_rest_lower(w)

    if lw in {"a", "an", "the"}:
        return lw
    if lw in {"and", "but", "for", "or", "nor"}:
        return lw
    if lw == "to":
        return lw
    if is_name_particle(lw):
        return lw
    if is_short_preposition(lw):
        return lw
    return cap_first_rest_lower(w)


def canonical_all_caps_acronym(w: str) -> str:
    core, tail = strip_trailing_punctuation(w)
    base, apos, has_suffix_s = split_acronym_suffix_robust(core)
    u_base = base.upper()
    for item in ACRONYMS_ALLCAPS:
        if item.upper() == u_base:
            if has_suffix_s:
                return f"{item}{apos}s{tail}"
            return f"{item}{tail}"
    return ""


def canonical_mixed_abbrev(w: str) -> str:
    u = w.upper()
    for item in ABBREV_MIXEDCASE:
        if item.upper() == u:
            return item
    return ""


def is_lower_camel_exception(w: str) -> bool:
    return w in LOWER_CAMEL_KEEP


def is_genus_token(w: str) -> bool:
    return w.strip().upper() in {g.upper() for g in GENUS_ALLOWLIST}


def looks_like_chemical_formula(w: str) -> bool:
    if len(w) < 2:
        return False
    if not w[0].isupper():
        return False
    upper_ct = lower_ct = digit_ct = 0
    for ch in w:
        if ch.isdigit():
            digit_ct += 1
        elif ch.isupper():
            upper_ct += 1
        elif ch.islower():
            lower_ct += 1
    return upper_ct >= 2 and (lower_ct >= 1 or digit_ct >= 1) and lower_ct <= 3


def title_case_compound_token(w: str, idx: int, total_words: int) -> str:
    parts, seps = split_keep_seps(w)
    for i, p in enumerate(parts):
        if not p:
            continue
        canon_mixed = canonical_mixed_abbrev(p)
        if canon_mixed:
            parts[i] = canon_mixed
            continue
        canon_acr = canonical_all_caps_acronym(p)
        if canon_acr:
            parts[i] = canon_acr
            continue
        if looks_like_chemical_formula(p) or is_lower_camel_exception(p):
            parts[i] = p
            continue

        lp = p.lower()
        prev_sep = seps[i - 1] if i > 0 else ""
        treat_as_start = prev_sep in {"—", "–"}

        if idx in {1, total_words} or treat_as_start or i in {0, len(parts) - 1}:
            parts[i] = cap_first_rest_lower(p)
        elif lp in {"a", "an", "the", "and", "but", "for", "or", "nor", "to"}:
            parts[i] = lp
        elif is_name_particle(lp) or is_short_preposition(lp):
            parts[i] = lp
        else:
            parts[i] = cap_first_rest_lower(p)

    out = parts[0]
    for i, sep in enumerate(seps):
        out = out + sep + parts[i + 1]
    return out


def split_keep_seps(w: str) -> tuple[list[str], list[str]]:
    parts = []
    seps = []
    cur = ""
    for ch in w:
        if ch in {"-", "—", "–"}:
            parts.append(cur)
            cur = ""
            seps.append(ch)
        else:
            cur += ch
    parts.append(cur)
    if not seps:
        seps = [""]
    return parts, seps


def cap_first_rest_lower(w: str) -> str:
    if not w:
        return w
    return w[0].upper() + w[1:].lower()


def is_short_preposition(lw: str) -> bool:
    if len(lw) >= 5:
        return False
    return lw in {
        "at", "by", "for", "from", "in", "into", "of", "off", "on", "onto",
        "out", "over", "past", "than", "till", "up", "upon", "with", "per",
        "via", "near", "like", "as",
    }


def is_name_particle(lw: str) -> bool:
    return lw in {"de", "del", "della", "der", "di", "du", "la", "le", "van", "von", "da", "dos", "das"}


def strip_trailing_punctuation(w: str) -> tuple[str, str]:
    core = w
    punct = ""
    while core:
        if is_trailing_punct_char(core[-1]):
            punct = core[-1] + punct
            core = core[:-1]
        else:
            break
    return core, punct


def is_trailing_punct_char(ch: str) -> bool:
    return ch in {".", ",", ";", ":", "!", "?", ")", "]", "}", "\"", "”", "’", "»", "…"}


def split_acronym_suffix_robust(w: str) -> tuple[str, str, bool]:
    base = w
    apos = ""
    has_suffix_s = False
    if not w:
        return base, apos, has_suffix_s
    if w[-1] not in {"s", "S"}:
        return base, apos, has_suffix_s
    if len(w) >= 2 and is_apostrophe_like(w[-2]):
        base = w[:-2]
        apos = w[-2]
        has_suffix_s = True
        return base, apos, has_suffix_s
    base = w[:-1]
    has_suffix_s = True
    return base, apos, has_suffix_s


def is_apostrophe_like(ch: str) -> bool:
    return ch in {"'", "’", "‘", "\u02bc"}


# ============================================================
# MAIN
# ============================================================


@dataclass
class RunStats:
    reviewed: int = 0
    changed: int = 0
    diff_lines: list[str] = field(default_factory=list)


def format_diff_block(number: int, style_name: str, original: str, desired: str) -> str:
    status = "CHANGED" if original != desired else "UNCHANGED"
    return (
        f"Heading {number} ({style_name}) [{status}]\n"
        f"CURRENT:  {original}\n"
        f"PROPOSED: {desired}\n"
    )


def run(doc, start_at_selection: bool = True, auto_apply: bool = False, dry_run: bool = False,
        diff_report_path: str | None = None) -> RunStats:
    stats = RunStats()
    if start_at_selection:
        start_index = get_start_paragraph_index_from_selection(doc)
    else:
        start_index = 1

    for i in range(start_index, doc.Paragraphs.Count + 1):
        p = doc.Paragraphs(i)
        if is_heading_paragraph(p, doc):
            stats.reviewed += 1
            if auto_apply:
                rng = p.Range.Duplicate
                if rng.End > rng.Start and (rng.Text.endswith("\r") or rng.Text.endswith("\x0d")):
                    rng.End -= 1
                if len(rng.Text) == 0:
                    continue
                desired = build_desired_heading_text_regex(rng.Text)
                if diff_report_path:
                    stats.diff_lines.append(format_diff_block(stats.reviewed, p.Range.Style.NameLocal, rng.Text, desired))
                if desired != rng.Text:
                    if not dry_run:
                        rng.Text = desired
                    stats.changed += 1
            else:
                try:
                    if dry_run:
                        desired = build_desired_heading_text_regex(p.Range.Text)
                        if diff_report_path:
                            stats.diff_lines.append(format_diff_block(stats.reviewed, p.Range.Style.NameLocal, p.Range.Text, desired))
                        if desired != p.Range.Text:
                            stats.changed += 1
                    else:
                        if diff_report_path:
                            desired = build_desired_heading_text_regex(p.Range.Text)
                            stats.diff_lines.append(format_diff_block(stats.reviewed, p.Range.Style.NameLocal, p.Range.Text, desired))
                        if review_one_heading_ask_apply(p, stats.reviewed):
                            stats.changed += 1
                except StopReview:
                    break
    if diff_report_path:
        with open(diff_report_path, "w", encoding="utf-8") as f:
            f.write("\n".join(stats.diff_lines))
    return stats


def main() -> int:
    ap = argparse.ArgumentParser(description="Title-case Word headings via Word automation.")
    ap.add_argument("docx", help="Path to the .docx file")
    ap.add_argument("--from-start", action="store_true", help="Start from the beginning instead of the cursor")
    ap.add_argument("--auto-apply", action="store_true", help="Apply changes without prompts")
    ap.add_argument("--visible", action="store_true", help="Show Word while running")
    ap.add_argument("--dry-run", action="store_true", help="Do not modify or save the document")
    ap.add_argument("--save-as", help="Save output to a new file path")
    ap.add_argument("--diff-report", help="Write a plain-text diff report for all headings")
    args = ap.parse_args()

    word = win32.Dispatch("Word.Application")
    word.Visible = bool(args.visible)

    doc = word.Documents.Open(args.docx)
    try:
        stats = run(
            doc,
            start_at_selection=not args.from_start,
            auto_apply=args.auto_apply,
            dry_run=args.dry_run,
            diff_report_path=args.diff_report,
        )
        win32api.MessageBox(
            0,
            f"Done.\r\nHeadings reviewed: {stats.reviewed}\r\nHeadings changed: {stats.changed}",
            "Title Case Review",
            win32con.MB_ICONINFORMATION,
        )
    finally:
        if not args.dry_run:
            if args.save_as:
                doc.SaveAs(args.save_as)
            else:
                doc.Save()
        doc.Close()
        word.Quit()

    return 0


if __name__ == "__main__":
    sys.exit(main())
