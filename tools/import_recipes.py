#!/usr/bin/env python3
"""
import_recipes.py

Batch-converts word processor recipes (.doc, .docx, .rtf, .wps, .wpd, .odt)
into .txt files laid out exactly as Recipe Scribe saves them.

Run on the command line from the root directory containing the program files.

    python3 tools/import_recipes.py ~/MomsRecipes ~/ConvertedRecipes

How it works
------------
1. LibreOffice converts each file to .docx rather than straight to text.
   That keeps the structure (lists, tables, bold, tabs) that says which
   part of the recipe a line belongs to.
2. The title, ingredients and directions are worked out from headings when
   there are any, and from the wording of each line when there are not.
3. The result goes through Recipe Scribe's own formatting.py and
   categories.py, so bullets, indents and the footer match the app.

The originals are only ever read. Every word of the original is checked
against the finished file. Anything the script is unsure about is still
converted, but goes into a "review" folder with the reason recorded in
import_report.csv.

Only needs LibreOffice, Python 3.8+, and the Recipe Scribe program files. 
No Python packages, no PyQt6, or any virtual env required.
"""

from __future__ import annotations

import argparse
import csv
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

EXTENSIONS = {".doc", ".docx", ".rtf", ".wps", ".wpd", ".odt"}
BATCH_SIZE = 40  # How many files to process at once
REVIEW_DIR = "review"
REPORT_NAME = "import_report.csv"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


# ----------------------------------------------------------------------
# Vocabulary - add to these lists to suit the collection
# ----------------------------------------------------------------------

INGREDIENT_HEADINGS = r"ingredients?(?: list)?|you(?:'ll| will) need|what you need"
DIRECTION_HEADINGS = (
    r"directions?|instructions?|method|preparation|procedure|steps|"
    r"to make|how to make(?: it)?|to prepare|cooking (?:directions|instructions)"
)
NOTE_HEADINGS = r"(?:cook'?s? |recipe )?(?:notes?|tips?|hints?|variations?)"

UNITS = (
    r"c|cups?|t|tsps?|teaspoons?|tb|tbs|tbsps?|tablespoons?|oz|ounces?|lbs?|"
    r"pounds?|pts?|pints?|qts?|quarts?|gal|gallons?|pkgs?|packages?|packets?|"
    r"envelopes?|cans?|jars?|box(?:es)?|bags?|sticks?|cloves?|slices?|dash|"
    r"pinch|dozen|doz|small|medium|large|bunch(?:es)?|heads?|stalks?|g|grams?|"
    r"kg|ml|l|lit(?:er|re)s?|bottles?|cartons?|containers?|tubs?|sprigs?"
)
VERBS = set(
    "add arrange bake baste beat blend boil break bring broil brown brush chill "
    "chop coat combine cook cool cover cream crumble crush cut dip dissolve "
    "divide drain drizzle drop dust fill flatten flip fold form freeze frost fry "
    "garnish gradually grate grease grill heat in keep knead ladle layer let line "
    "lower make mash melt microwave mix peel pierce place pour preheat prepare "
    "press put reduce refrigerate remove repeat return rinse roast roll rub "
    "saute sauté scald scrape season serve set shake shape sift simmer slice "
    "slowly soak spoon spray spread sprinkle stir store strain stuff take toast "
    "top toss transfer turn use using warm wash whip whisk while when wrap".split()
)

# Preferred abbreviations. Change the text on the right to change the output.
TABLESPOON = "Tbsp"
TEASPOON = "tsp"
OUNCE = "oz"
POUND = "lb"      # one pound or less: "1 lb", "1/2 lb"
POUNDS = "lbs"    # more than one: "2 lbs", "1 1/2 lbs"

# ----------------------------------------------------------------------
# Patterns
# ----------------------------------------------------------------------

_I = re.IGNORECASE
_SUFFIX = r"(?P<part>\s+for\s+[^:.]{1,40})?\s*(?P<colon>:|-|–)?\s*"


def _heading(words: str) -> "re.Pattern[str]":
    return re.compile(rf"^\W*(?P<word>{words}){_SUFFIX}(?P<rest>.*)$", _I)


ING_HEAD = _heading(INGREDIENT_HEADINGS)
DIR_HEAD = _heading(DIRECTION_HEADINGS)
NOTE_HEAD = _heading(NOTE_HEADINGS)

# Standalone facts about a recipe that belong to neither section.
META = re.compile(
    r"^(?i:serves|servings?|yields?|makes|source|from|recipe (?:from|by)|"
    r"prep(?:aration)? time|cook(?:ing)? time|total time|bak(?:e|ing) time|"
    r"oven temp(?:erature)?|calories|per serving|submitted by|kitchen of)\b"
    r"(?:\s*:|\s+(?:about\s+|approx\.?\s+)?[\d½¼¾]|\s+[A-Z])",
)
META_I = re.compile(META.pattern.replace(r"|\s+[A-Z])", ")"), _I)
URL = re.compile(r"^(?:https?://|www\.)", _I)

QUANTITY = re.compile(
    r"^(?:about |approx\.? )?(?:\d|[½¼¾⅓⅔⅛⅜⅝⅞⅕]|\.\d|"
    r"(?:one|two|three|four|five|six|seven|eight|nine|ten|twelve|half|a|an)\s+"
    rf"(?:{UNITS})\b)",
    _I,
)
NOT_A_VERB = re.compile(r"(?:cream (?:cheese|of|style)|(?:cream|chill|dust|top)$)", _I)
BARE_QUANTITY = re.compile(
    rf"^[\d\s/.,½¼¾⅓⅔⅛⅜⅝⅞⅕–-]+(?:\s*(?:{UNITS})\.?)?$", _I
)
STEP = re.compile(r"^(?:step\s*)?(\d{1,2})\s*(?:[.):]\s+|[.)](?=[A-Za-z]))", _I)
BULLET = re.compile(
    r"^(?:[•·●○▪■□◦‣∙*\u2751\u2756\uf000-\uf0ff]+\s*|[-–—]+\s+|o\s{2,})"
)
COLUMN_GAP = re.compile(r"\t+| {4,}")
SENTENCE_END = re.compile(r"[.!?:)\"”]$")
SENTENCE_SPLIT = re.compile(r"(?<=[a-z)°\d][.!?])\s+(?=[A-Z])")
WORD = re.compile(r"[^\W_]+")


# ----------------------------------------------------------------------
# Reading the .docx
# ----------------------------------------------------------------------

@dataclass
class Line:
    text: str
    bold: bool = False
    kind: str = ""       # "", "bullet" or "number": Word's automatic lists
    para_start: bool = True


@dataclass
class Document:
    lines: List[Line] = field(default_factory=list)
    all_words: Counter = field(default_factory=Counter)
    has_images: bool = False


def _skip_fallback(element: ET.Element):
    """Yields descendants, skipping the duplicate copy Word keeps of text boxes."""
    for child in element:
        if child.tag == MC_FALLBACK:
            continue
        yield child
        yield from _skip_fallback(child)


def _on(properties: Optional[ET.Element], tag: str) -> bool:
    node = properties.find(W + tag) if properties is not None else None
    return node is not None and node.get(W + "val", "true") not in ("0", "false", "none")


class DocxReader:
    def __init__(self, path: Path):
        self.zip = zipfile.ZipFile(path)
        self.list_kinds = self._read_list_kinds()
        self.bold_styles, self.style_lists = self._read_styles()

    def _xml(self, name: str) -> Optional[ET.Element]:
        try:
            return ET.fromstring(self.zip.read(name))
        except KeyError:
            return None

    def _read_list_kinds(self) -> Dict[Tuple[str, str], str]:
        root = self._xml("word/numbering.xml")
        if root is None:
            return {}
        abstract = {}
        for node in root.findall(W + "abstractNum"):
            for level in node.findall(W + "lvl"):
                fmt = level.find(W + "numFmt")
                value = fmt.get(W + "val") if fmt is not None else "none"
                kind = {"bullet": "bullet", "none": ""}.get(value, "number")
                abstract[node.get(W + "abstractNumId"), level.get(W + "ilvl")] = kind
        kinds = {}
        for num in root.findall(W + "num"):
            ref = num.find(W + "abstractNumId")
            for (abstract_id, level), kind in abstract.items():
                if ref is not None and abstract_id == ref.get(W + "val"):
                    kinds[num.get(W + "numId"), level] = kind
        return kinds

    def _read_styles(self):
        root = self._xml("word/styles.xml")
        bold, lists = set(), {}
        for style in root.findall(W + "style") if root is not None else []:
            style_id = style.get(W + "styleId")
            if _on(style.find(W + "rPr"), "b"):
                bold.add(style_id)
            kind = self._list_kind(style.find(W + "pPr"))
            if kind:
                lists[style_id] = kind
        return bold, lists

    def _list_kind(self, p_pr: Optional[ET.Element]) -> Optional[str]:
        num = p_pr.find(W + "numPr") if p_pr is not None else None
        if num is None:
            return None
        num_id, level = num.find(W + "numId"), num.find(W + "ilvl")
        if num_id is None:
            return None
        return self.list_kinds.get(
            (num_id.get(W + "val"), level.get(W + "val") if level is not None else "0"), ""
        )

    def read(self) -> Document:
        doc = Document()
        doc.has_images = any(n.startswith("word/media/") for n in self.zip.namelist())
        for name in self.zip.namelist():
            if re.match(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$", name):
                root = self._xml(name)
                for para in root.iter(W + "p"):
                    # Joined per paragraph: Word can split a word across runs.
                    text = "".join(
                        l.text + "\n" for l in self._paragraph(para, nested=False)
                    )
                    doc.all_words.update(content_words(text))
                for fallback in root.iter(MC_FALLBACK):
                    for para in fallback.iter(W + "p"):
                        doc.all_words.subtract(content_words("".join(
                            l.text + "\n" for l in self._paragraph(para, nested=False)
                        )))
        body = self._xml("word/document.xml").find(W + "body")
        self._blocks(body, doc.lines)
        return doc

    def _blocks(self, parent: ET.Element, out: List[Line]) -> None:
        for child in parent:
            if child.tag == W + "p":
                out.extend(self._paragraph(child))
            elif child.tag == W + "tbl":
                self._table(child, out)
            elif child.tag in (W + "sdt", W + "sdtContent"):
                self._blocks(child, out)

    def _table(self, table: ET.Element, out: List[Line]) -> None:
        rows = []
        for row in table.findall(W + "tr"):
            cells = []
            for cell in row.findall(W + "tc"):
                lines: List[Line] = []
                self._blocks(cell, lines)
                cells.append(lines)
            rows.append(cells)

        def flat(cell: List[Line]) -> str:
            return " ".join(l.text.strip() for l in cell if l.text.strip())

        # "2 cups | flour" is one ingredient spread over a row. Otherwise
        # the table is a page layout, so read down each column in turn.
        firsts = [flat(r[0]) for r in rows if len(r) > 1 and flat(r[0])]
        if firsts and sum(bool(BARE_QUANTITY.match(f)) for f in firsts) > len(firsts) / 2:
            for row in rows:
                out.append(Line(" ".join(filter(None, map(flat, row)))))
        else:
            for column in range(max(map(len, rows), default=0)):
                for row in rows:
                    if column < len(row):
                        out.extend(row[column])
                out.append(Line(""))

    def _paragraph(self, para: ET.Element, nested: bool = True) -> List[Line]:
        p_pr = para.find(W + "pPr")
        style = p_pr.find(W + "pStyle") if p_pr is not None else None
        style_id = style.get(W + "val") if style is not None else None
        kind = self._list_kind(p_pr)
        if kind is None:
            kind = self.style_lists.get(style_id, "")

        text, bold_flags, boxes = "", [], []

        def walk(node: ET.Element, bold: bool) -> None:
            nonlocal text
            for child in node:
                tag = child.tag
                if tag == MC_FALLBACK:
                    continue
                if tag == W + "txbxContent":
                    boxes.append(child)
                elif tag == W + "r":
                    r_pr = child.find(W + "rPr")
                    explicit = r_pr.find(W + "b") if r_pr is not None else None
                    walk(child, _on(r_pr, "b") if explicit is not None
                         else style_id in self.bold_styles)
                elif tag == W + "t":
                    text += child.text or ""
                    if (child.text or "").strip():
                        bold_flags.append(bold)
                elif tag == W + "tab":
                    text += "\t"
                elif tag in (W + "br", W + "cr"):
                    text += "\n"
                elif tag == W + "noBreakHyphen":
                    text += "-"
                elif tag == W + "sym":
                    code = int(child.get(W + "char", "F020"), 16) & 0xFF
                    text += "°" if code == 0xB0 else " "
                elif tag not in (W + "pPr", W + "rPr"):
                    walk(child, bold)

        walk(para, False)
        bold = bool(bold_flags) and all(bold_flags)
        lines = [
            Line(clean(part), bold, kind if i == 0 else "", para_start=i == 0)
            for i, part in enumerate(text.split("\n"))
        ]
        if nested:
            for box in boxes:
                self._blocks(box, lines)
        return lines


def clean(text: str) -> str:
    text = re.sub(r"[\u00a0\u2002-\u200a\u202f]", " ", text)
    text = re.sub(r"[\u00ad\u200b-\u200f\ufeff\x00-\x08\x0b-\x1f]", "", text)
    return text.replace("\uf0b0", "°").strip(" \r")


# ----------------------------------------------------------------------
# Measurement abbreviations
# ----------------------------------------------------------------------

_FRACTIONS = "½¼¾⅓⅔⅛⅜⅝⅞⅕"
_NUMBER_WORDS = (
    "one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|"
    "fifteen|sixteen|half|quarter|few|several|couple(?: of)?"
)
_AMOUNT = (
    rf"(?P<amount>(?<![\w#])(?:(?:\d+[\s-]+)?\d+\s*[/⁄]\s*\d+|"
    rf"(?:\d+[\s-]*)?[{_FRACTIONS}]|\d*\.?\d+|(?i:{_NUMBER_WORDS})(?!\w)))"
)
_FILLER = r"(?P<gap>[\s-]*(?:(?i:heaping|heaped|level|rounded|scant|generous|fluid|fl\.?|full|more|an?)\s+)*)"
# Longest first. T and t differ only by case, so they stay case-sensitive.
_WORD_UNITS = {
    "tbsp": r"tablespoons?",
    "tsp": r"teaspoons?",
    "oz": r"ounces?",
    "lb": r"pounds?(?!\s+cakes?\b)",
}
_SHORT_UNITS = {
    "tbsp": r"(?i:tblsps?|tblsp|tbsps?|tbls?|tbs?)|T",
    "tsp": r"(?i:tsps?|teasp)|t",
    "oz": r"(?i:ozs?)",
    "lb": r"(?i:lbs?)",
}
_MEASURE = re.compile(
    _AMOUNT + _FILLER + "(?:"
    + "|".join(rf"(?P<{k}_word>(?i:{v}))" for k, v in _WORD_UNITS.items()) + "|"
    + "|".join(rf"(?P<{k}_short>{v})" for k, v in _SHORT_UNITS.items())
    + r")(?![\w'’]|-bone)(?P<dot>\.?)"
)
_SPOON = re.compile(r"\b(?:(?P<tbsp>tablespoons?)|teaspoons?)\b", _I)


def _more_than_one(amount: str) -> bool:
    amount = amount.lower()
    if amount in ("one", "half", "quarter"):
        return False
    if re.search(r"[a-z]", amount):
        return True
    fraction = re.search(rf"\d+\s*[/⁄]\s*\d+|[{_FRACTIONS}]", amount)
    if fraction:
        return bool(re.search(r"\d", amount[:fraction.start()]))
    return float(amount) > 1


def abbreviate(text: str) -> str:
    """
    Rewrites an ingredient line with the preferred abbreviations:
    "2 tablespoons" and "2 T." become "2 Tbsp". "Pound cake" is left alone.
    Directions are never passed through here.
    """
    def swap(match: "re.Match[str]") -> str:
        name = next(k for k, v in match.groupdict().items()
                    if v and k.endswith(("_word", "_short")))
        unit, form = name.split("_")
        if match.group(name) == "T" and text.isupper():
            return match.group(0)  # all capitals: can't tell T from t
        gap = match.group("gap") or " "
        if unit == "lb":
            plural = _more_than_one(match.group("amount")) and gap != "-"
            new = POUNDS if plural else POUND
        else:
            new = {"tbsp": TABLESPOON, "tsp": TEASPOON, "oz": OUNCE}[unit]
        dot = "" if form == "short" else match.group("dot")  # "tsp." -> "tsp"
        return match.group("amount") + gap + new + dot

    text = _MEASURE.sub(swap, text)
    # Spoons without a number, such as "heaping teaspoon cocoa".
    return _SPOON.sub(lambda m: TABLESPOON if m.group("tbsp") else TEASPOON, text)


def unclear_spoon(text: str) -> bool:
    """"1 T. SALT" typed in all capitals could be either size of spoon."""
    match = _MEASURE.search(text) if text.isupper() else None
    return bool(match and match.group("tbsp_short") == "T")


_CANONICAL = [
    (re.compile(rf"^(?:{pattern})$", _I), name) for name, pattern in (
        ("tbsp", r"tablespoons?|tblsps?|tbsps?|tbls?|tbs?"),
        ("tsp", r"teaspoons?|tsps?|teasp"),
        ("oz", r"ounces?|ozs?"), ("lb", r"pounds?|lbs?"))
]


def canonical(word: str) -> str:
    """One spelling per unit, so abbreviating doesn't look like lost text."""
    return next((name for pattern, name in _CANONICAL if pattern.match(word)), word)


def words(text: str) -> List[str]:
    return WORD.findall(text.lower())


def content_words(text: str) -> List[str]:
    """words() without step numbers, which the converter may rewrite."""
    found = []
    for line in text.split("\n"):
        line = re.sub(r"(?<=\d)(?=(?:tb|ts|oz|lb|tab|tea|ou|po|t\b))", " ",
                      STEP.sub("", line.strip()), flags=_I)
        # A lone "t" is skipped: it may have become Tbsp or tsp.
        found += [canonical(w) for w in words(line) if w != "t"]
    return found


# ----------------------------------------------------------------------
# Sorting lines into sections
# ----------------------------------------------------------------------

@dataclass
class Recipe:
    title: str = ""
    ingredients: List[str] = field(default_factory=list)
    directions: List[str] = field(default_factory=list)
    flags: List[str] = field(default_factory=list)


def match_heading(line: Line, pattern: "re.Pattern[str]") -> Optional[Tuple[str, str]]:
    """
    Returns (part, rest) if the line is a heading: "Directions", "Directions
    for crust:", or "Ingredients: 1 cup sugar" with content after the colon.
    """
    match = pattern.match(line.text.strip())
    if not match:
        return None
    rest = match.group("rest").strip()
    if rest and match.group("colon") != ":":
        return None
    return (match.group("part") or "").strip(), rest


def is_subheading(line: Line, mostly_bold: bool = False) -> bool:
    """A label inside a section, such as "For the Gravy" or "TOPPING:"."""
    text = line.text.strip()
    if not text or len(text) > 50 or QUANTITY.match(text) or STEP.match(text):
        return False
    if line.kind or BULLET.match(text) or not WORD.search(text):
        return False
    if text.endswith(":"):
        return True
    if text.endswith((".", ",", "!")) or len(text.split()) > 7:
        return False
    return (
        bool(re.match(r"for (?:the )?\w+", text, _I))
        or (text.isupper() and len(text) > 3)
        or (line.bold and not mostly_bold)
    )


def is_meta(text: str) -> bool:
    text = text.strip()
    return len(text) < 90 and bool(META_I.match(text) or META.match(text) or URL.match(text))


def direction_score(line: Line) -> float:
    """Positive for a direction, negative for an ingredient, 0 for unsure."""
    text = BULLET.sub("", line.text.strip())
    if not text or is_subheading(line):
        return 0
    if STEP.match(text):
        return 3
    first = words(text)[:1]
    score = 0.0
    if QUANTITY.match(text):
        score -= 3
    if first and first[0] in VERBS and not NOT_A_VERB.match(text):
        score += 2.5
    if len(text) > 80:
        score += 2
    elif len(text) < 40:
        score -= 1
    if len(text.split()) > 5 and text.endswith("."):
        score += 1
    if line.kind == "number":
        score += 1.5
    elif line.kind == "bullet":
        score -= 0.5
    return score


def find_split(lines: List[Line]) -> Tuple[int, bool]:
    """
    Finds where ingredients stop and directions start when no heading says
    so. Returns the index and whether the two halves separate cleanly.
    """
    scores = [direction_score(l) for l in lines]
    best, best_total = 0, float("-inf")
    for i in range(len(lines) + 1):
        total = sum(scores[i:]) - sum(scores[:i])
        if total > best_total:
            best, best_total = i, total
    misfits = sum(s > 0 for s in scores[:best]) + sum(s < 0 for s in scores[best:])
    clear = misfits <= max(1, sum(s != 0 for s in scores) // 10)
    # A label or blank just above the first step belongs with the directions.
    while best and lines[best - 1].text.strip() and is_subheading(lines[best - 1]):
        best -= 1
    return best, clear


def expand_columns(lines: List[Line]) -> List[Line]:
    """
    Undoes side-by-side ingredients typed with tabs. Reads down the left
    column and then the right, over each run of consecutive rows.
    """
    out: List[Line] = []
    pending: List[List[Line]] = []

    def flush() -> None:
        for column in range(max(map(len, pending), default=0)):
            out.extend(row[column] for row in pending if column < len(row))
        pending.clear()

    for line in lines:
        parts = [p.strip() for p in COLUMN_GAP.split(line.text) if p.strip()]
        if len(parts) > 1 and all(
            QUANTITY.match(p) and not BARE_QUANTITY.match(p) for p in parts
        ):
            pending.append([Line(p, line.bold, line.kind) for p in parts])
            continue
        flush()
        out.append(Line(re.sub(r"\s+", " ", line.text).strip(),
                        line.bold, line.kind, line.para_start))
    flush()
    return out


def trim_blanks(lines: List[str]) -> List[str]:
    out: List[str] = []
    for line in lines:
        if line or (out and out[-1]):
            out.append(line)
    while out and not out[-1]:
        out.pop()
    return out


def build_ingredients(lines: List[Line]) -> List[str]:
    lines = expand_columns(lines)
    items = [l for l in lines if l.text]
    blanks = sum(
        1 for a, b in zip(lines, lines[1:]) if a.text and not b.text
    )
    keep_blanks = blanks < len(items) / 2  # otherwise it is just double spacing
    mostly_bold = sum(l.bold for l in items) > len(items) / 2
    typed_numbers = sum(bool(STEP.match(l.text)) for l in items) > len(items) / 2

    out: List[str] = []
    for line in lines:
        if not line.text:
            if keep_blanks:
                out.append("")
            continue
        if is_subheading(line, mostly_bold):
            out += ["", "." + line.text]
            continue
        text = BULLET.sub("", line.text)
        if typed_numbers:
            text = STEP.sub("", text)
        # A long ingredient that was wrapped by hand onto a second line.
        if out and out[-1] and not out[-1].startswith(".") and (
            text.startswith("(")
            or (out[-1].endswith((",", "-")) and text[:1].islower()
                and not QUANTITY.match(text))
        ):
            out[-1] += " " + text
        elif text:
            # A leading period (".5 oz") would be taken for the no-bullet mark.
            out.append("0" + text if re.match(r"\.\d", text) else text)
    return trim_blanks(out)


def build_directions(lines: List[Line], number: bool, sentences: bool) -> List[str]:
    lines = [Line(re.sub(r"\s+", " ", l.text).strip(), l.bold, l.kind, l.para_start)
             for l in lines]

    # Rejoin sentences broken by pressing Enter at the edge of the page.
    joined: List[Line] = []
    for line in lines:
        prev = joined[-1] if joined else None
        if (
            prev and prev.text and line.text and not line.kind
            and not SENTENCE_END.search(prev.text)
            and not STEP.match(line.text) and not BULLET.match(line.text)
            and not is_subheading(prev) and not is_subheading(line)
            and (line.text[0].islower() or line.text[0] in "(&"
                 or line.text[0].isdigit()
                 or (len(prev.text) > 55 and words(line.text)[:1]
                     and words(line.text)[0] not in VERBS))
        ):
            prev.text += " " + line.text
        else:
            joined.append(line)

    items = [l for l in joined if l.text]
    mostly_bold = sum(l.bold for l in items) > len(items) / 2
    typed = any(STEP.match(l.text) for l in items)
    listed = any(l.kind == "number" for l in items)

    if sentences and not typed and not listed:
        joined = [Line(s, l.bold) for l in joined
                  for s in (SENTENCE_SPLIT.split(l.text) if l.text else [""])]

    out: List[str] = []
    counter = 0
    for line in joined:
        if not line.text:
            continue
        if is_subheading(line, mostly_bold):
            out += ["", "." + line.text, ""]
            counter = 0
            continue
        match = STEP.match(line.text)
        text = BULLET.sub("", line.text)
        if match:
            counter = int(match.group(1))
            out += ["", f"{counter}. {line.text[match.end():]}"]
        elif line.kind == "number" or (number and not typed and not listed):
            counter += 1
            out += ["", f"{counter}. {text}"]
        else:
            if not (typed or listed) and out:
                out.append("")
            out.append(text.lstrip("."))
    return trim_blanks(out)


def parse(doc: Document, fallback_title: str, number: bool, sentences: bool) -> Recipe:
    recipe = Recipe()
    intro: List[Line] = []
    ingredients: List[Line] = []
    directions: List[Line] = []
    notes: List[str] = []
    seen = {"ingredients": 0, "directions": 0}

    lines = list(doc.lines)
    while lines and not lines[0].text.strip():
        lines.pop(0)

    # Title: the first line, unless the recipe starts straight in.
    recipe.title = fallback_title
    if lines:
        first = lines[0]
        text = re.sub(r"\s+", " ", first.text).strip()
        text = re.sub(r"^(?:recipe(?: name)?|title|name)\s*:\s*", "", text, flags=_I)
        if (
            len(text) <= 70 and not text.endswith((".", ","))
            and (not QUANTITY.match(text) or first.bold)
            and not is_meta(text)
            and not any(match_heading(first, h) for h in (ING_HEAD, DIR_HEAD, NOTE_HEAD))
            and WORD.search(text)
        ):
            recipe.title = text.rstrip(":").strip()
            lines.pop(0)
        else:
            recipe.flags.append("no title found, used the file name")

    target = intro
    in_notes = False
    for line in lines:
        text = line.text.strip()
        for name, pattern, bucket in (
            ("ingredients", ING_HEAD, ingredients), ("directions", DIR_HEAD, directions)
        ):
            found = match_heading(line, pattern)
            if found:
                part, rest = found
                seen[name] += 1
                if name == "ingredients" and seen["directions"]:
                    # A second recipe in the same file: label its lines.
                    while target and not target[-1].text.strip():
                        target.pop()
                    if target and len(target[-1].text) < 50 and not in_notes:
                        label = target.pop().text.strip().rstrip(":") + ":"
                        ingredients.append(Line(label))
                        directions.append(Line(label))
                target, in_notes = bucket, False
                if part:
                    bucket.append(Line(part[0].upper() + part[1:] + ":", bold=True))
                if rest:
                    bucket.append(Line(rest))
                break
        else:
            note = match_heading(line, NOTE_HEAD)
            if note:
                notes += ["", text]
                in_notes = not note[1]  # a bare heading owns what follows it
            elif in_notes:
                notes.append(re.sub(r"\s+", " ", BULLET.sub("", text)))
            elif is_meta(text) and not line.kind:
                notes.append(re.sub(r"\s+", " ", text))
            else:
                target.append(line)

    if seen["ingredients"]:
        # Anything between the title and "Ingredients" is a description.
        notes = [re.sub(r"\s+", " ", l.text) for l in intro] + notes
        if not seen["directions"]:
            split, clear = find_split(ingredients)
            ingredients, directions = ingredients[:split], ingredients[split:]
            if not clear:
                recipe.flags.append("unsure where the directions start")
    elif seen["directions"]:
        ingredients = intro
        if sum(direction_score(l) > 0 for l in intro) > 1:
            recipe.flags.append("ingredients may include other text")
    else:
        split, clear = find_split(intro)
        ingredients, directions = intro[:split], intro[split:]
        if not clear:
            recipe.flags.append("unsure where the directions start")

    if max(seen.values()) > 1:
        recipe.flags.append("repeated headings, may be more than one recipe")

    filled = [l for l in ingredients if l.text.strip()]
    if len(filled) == 1:
        # "1 cup mayo, 1/2 cup milk": split only where a new amount begins.
        pieces = re.split(r"[,;]\s+(?=[\d½¼¾⅓⅔.])", filled[0].text.strip())
        if len(pieces) > 1:
            ingredients = [Line(piece) for piece in pieces]
            recipe.flags.append("ingredients were all on one line")
    recipe.ingredients = build_ingredients(ingredients)
    recipe.directions = build_directions(directions, number, sentences)
    if not recipe.ingredients:
        recipe.flags.append("no ingredients found")
    if not recipe.directions:
        recipe.flags.append("no directions found")

    notes = trim_blanks(notes)
    if notes:
        recipe.directions += [""] * bool(recipe.directions) + [
            "." + n if n else "" for n in notes
        ]
    return recipe


# ----------------------------------------------------------------------
# Writing, using Recipe Scribe's own modules
# ----------------------------------------------------------------------

def load_app_modules(app_src: Optional[Path]):
    here = Path(__file__).resolve().parent
    for folder in filter(None, (app_src, here.parent / "src", here)):
        if (folder / "formatting.py").is_file() and (folder / "categories.py").is_file():
            sys.path.insert(0, str(folder))
            import categories
            import formatting
            return formatting, categories
    sys.exit(
        "Can't find Recipe Scribe's formatting.py and categories.py.\n"
        "Put this script in the repo's tools/ folder, or pass --app-src /path/to/src"
    )


def render(recipe: Recipe, category: Optional[str], bullets: bool, formatting, categories) -> str:
    """Mirrors RecipeEntryPage._build_recipe_body() and save_recipe()."""
    body = "\n".join([
        "", recipe.title, "", "Ingredients", "",
        *formatting.format_ingredients(recipe.ingredients, bullets),
        "", "Directions", "",
        *formatting.format_directions(recipe.directions),
    ])
    return categories.attach_category(body, category)


def missing_words(doc: Document, text: str) -> List[str]:
    """Words in the original that did not make it into the finished file."""
    lost = doc.all_words - Counter(content_words(text))
    # Headings get replaced by the app's own, and step numbers are rewritten.
    replaceable = re.compile(rf"(?:{INGREDIENT_HEADINGS}|{DIRECTION_HEADINGS})$", _I)
    heading_words = {w for l in doc.lines
                     for p in (ING_HEAD, DIR_HEAD)
                     for m in [match_heading(l, p)] if m is not None
                     for w in words(p.match(l.text.strip()).group("word"))}
    return sorted(
        w for w in lost
        if w not in heading_words and not replaceable.match(w)
        and w not in ("recipe", "title", "name")
    )


# ----------------------------------------------------------------------
# LibreOffice
# ----------------------------------------------------------------------

def convert_to_docx(files: List[Path], work: Path) -> Dict[Path, Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        sys.exit("LibreOffice (soffice) was not found.")

    staged, out_dir = work / "in", work / "out"
    staged.mkdir()
    out_dir.mkdir()
    # Numbered copies: odd characters and repeated names can't collide, and
    # LibreOffice never touches the originals.
    copies = {}
    for i, source in enumerate(files):
        copy = staged / f"{i:05d}{source.suffix.lower()}"
        shutil.copyfile(source, copy)
        copies[source] = copy

    def run(batch: List[Path], timeout: int) -> None:
        # A private profile lets this work while LibreOffice is open.
        command = [
            soffice, f"-env:UserInstallation={(work / 'profile').as_uri()}",
            "--headless", "--convert-to", "docx:MS Word 2007 XML",
            "--outdir", str(out_dir), *map(str, batch),
        ]
        try:
            subprocess.run(command, stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, timeout=timeout)
        except subprocess.TimeoutExpired:
            pass

    def result(copy: Path) -> Path:
        return out_dir / (copy.stem + ".docx")

    pending = list(copies.values())
    for i in range(0, len(pending), BATCH_SIZE):
        run(pending[i:i + BATCH_SIZE], 60 + 15 * BATCH_SIZE)
        print(f"  read {min(i + BATCH_SIZE, len(pending))} of {len(pending)}", flush=True)
    # One bad file can take down its whole batch, so retry stragglers alone.
    for copy in pending:
        if not result(copy).exists():
            run([copy], 90)
    return {s: result(c) for s, c in copies.items() if result(c).exists()}


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def find_sources(root: Path) -> List[Path]:
    return sorted(
        p for p in root.rglob("*")
        if p.is_file() and p.suffix.lower() in EXTENSIONS
        and not p.name.startswith(("~$", "."))
    )


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert word processor recipes to Recipe Scribe text files.")
    parser.add_argument("source", type=Path, help="folder of original recipes")
    parser.add_argument("output", type=Path, help="new folder for the .txt files")
    parser.add_argument("--category", help="category to record on every recipe")
    parser.add_argument("--category-from-folder", action="store_true",
                        help="use each recipe's subfolder name as its category")
    parser.add_argument("--no-number", action="store_true",
                        help="don't number directions that weren't numbered")
    parser.add_argument("--split-sentences", action="store_true",
                        help="make each sentence of unnumbered directions its own step")
    parser.add_argument("--keep-units", action="store_true",
                        help="don't abbreviate tablespoon, teaspoon, pound and ounce")
    parser.add_argument("--no-bullets", action="store_true",
                        help="match the app with Use Bullet Points off")
    parser.add_argument("--keep-title-case", action="store_true",
                        help="match the app with Format Filename off")
    parser.add_argument("--app-src", type=Path, help="Recipe Scribe's src folder")
    parser.add_argument("--force", action="store_true",
                        help="write into a folder that already has files in it")
    args = parser.parse_args()

    source, output = args.source.expanduser().resolve(), args.output.expanduser().resolve()
    if not source.is_dir():
        sys.exit(f"Not a folder: {source}")
    if output == source or source in output.parents:
        sys.exit("The output folder must be outside the originals' folder.")
    if output.exists() and any(output.iterdir()) and not args.force:
        sys.exit(f"{output} already has files in it. Pick a new folder, or use "
                 "--force to overwrite (this would undo edits made there).")
    formatting, categories = load_app_modules(args.app_src)

    files = find_sources(source)
    if not files:
        sys.exit(f"No recipes found in {source}")
    print(f"Converting {len(files)} files...", flush=True)
    output.mkdir(parents=True, exist_ok=True)

    report, used = [], set()
    # Not in /tmp, which the Snap build of LibreOffice can't see.
    with tempfile.TemporaryDirectory(prefix="working_", dir=output) as tmp:
        converted = convert_to_docx(files, Path(tmp))
        if not converted:
            sys.exit("LibreOffice didn't convert anything. Try one file by hand:\n"
                     f"  soffice --headless --convert-to docx '{files[0]}'")
        for path in files:
            relative = path.relative_to(source)
            if path not in converted:
                report.append([str(relative), "", "FAILED", "LibreOffice could not open it"])
                continue
            try:
                doc = DocxReader(converted[path]).read()
                letters = "".join(l.text for l in doc.lines)
                if sum(c > "\u2fff" or c == "\ufffd" for c in letters) > len(letters) / 5:
                    raise ValueError("damaged file, only gibberish came out")
                recipe = parse(doc, path.stem.replace("_", " ").strip(),
                               not args.no_number, args.split_sentences)
                if not args.keep_units:
                    if any(map(unclear_spoon, recipe.ingredients)):
                        recipe.flags.append("T could mean Tbsp or tsp, left as typed")
                    recipe.ingredients = [abbreviate(l) for l in recipe.ingredients]
                category = args.category
                if args.category_from_folder and relative.parent.parts:
                    category = relative.parent.parts[-1]
                text = render(recipe, category, not args.no_bullets, formatting, categories)
            except Exception as error:  # keep going; one odd file shouldn't stop the rest
                report.append([str(relative), "", "FAILED", str(error) or type(error).__name__])
                continue

            if doc.has_images:
                recipe.flags.append("contains a picture, which text can't hold")
            lost = missing_words(doc, text)
            if lost:
                recipe.flags.append("text not carried over: " + " ".join(lost[:15]))

            name = formatting.format_filename(recipe.title, not args.keep_title_case)
            name = re.sub(r'[/\\:*?"<>|]', "-", name).strip(".- ") or "untitled"
            stem, n = name, 2
            while (relative.parent, name.lower()) in used:
                name, n = f"{stem}_{n}", n + 1
            if name != stem:
                recipe.flags.append(f"same title as another recipe ({stem})")
            used.add((relative.parent, name.lower()))

            folder = output / REVIEW_DIR if recipe.flags else output
            target = folder / relative.parent / f"{name}.txt"
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(text, encoding="utf-8", newline="\n") if sys.version_info >= (3, 10) \
                else target.write_bytes(text.encode("utf-8"))
            report.append([str(relative), str(target.relative_to(output)),
                           "REVIEW" if recipe.flags else "OK", "; ".join(recipe.flags)])

    with open(output / REPORT_NAME, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["original", "converted", "status", "reason"])
        writer.writerows(sorted(report, key=lambda r: ("FAILED", "REVIEW", "OK").index(r[2])))

    counts = Counter(row[2] for row in report)
    print(f"\n{counts['OK']} converted cleanly")
    print(f"{counts['REVIEW']} converted, but worth a look (in {output / REVIEW_DIR})")
    print(f"{counts['FAILED']} could not be converted")
    print(f"Details: {output / REPORT_NAME}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
