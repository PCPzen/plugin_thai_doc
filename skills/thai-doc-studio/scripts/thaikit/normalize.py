"""Reversible Thai text normalization & deterministic defect detector (`ING-05`)."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

# Invisible / problematic Unicode characters
ZW_CHARS_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")
DECOMPOSED_SARA_AM_RE = re.compile(r"\u0e4d\u0e32")  # ํ + า instead of ำ (\u0e33)
# Misplaced tone mark BEFORE above/below vowel (e.g., ่ + ิ -> ิ + ่)
TONE_BEFORE_VOWEL_RE = re.compile(r"([\u0e48-\u0e4b])([\u0e31\u0e34-\u0e3a\u0e47])")
# Duplicate consecutive combining tone marks or above/below vowels
DUP_MARK_RE = re.compile(r"([\u0e31\u0e34-\u0e3a\u0e47-\u0e4e])\1+")
DOUBLE_SPACE_RE = re.compile(r"(?<=\S) {2,}(?=\S)")
SPACE_BEFORE_MAIYAMOK_RE = re.compile(r" +([ๆฯ])")
NBSP_RE = re.compile(r"\u00a0")


@dataclass
class TextTransform:
    kind: str
    count: int
    sample: str = ""


@dataclass
class NormalizeResult:
    original: str
    normalized: str
    transforms: list[TextTransform] = field(default_factory=list)

    @property
    def changed(self) -> bool:
        return self.original != self.normalized


def normalize_thai(text: str, *, fix_maiyamok_space: bool = True, fix_double_space: bool = True) -> NormalizeResult:
    """Normalize Thai text deterministically and log every transformation."""
    cur = text
    transforms: list[TextTransform] = []

    # 1. NFC normalization
    nfc = unicodedata.normalize("NFC", cur)
    if nfc != cur:
        transforms.append(TextTransform("nfc", 1))
        cur = nfc

    # 2. Decomposed Sara Am (ํ + า -> ำ)
    cur, n = DECOMPOSED_SARA_AM_RE.subn("\u0e33", cur)
    if n:
        transforms.append(TextTransform("decomposed_sara_am", n))

    # 3. Tone mark before vowel swap
    cur, n = TONE_BEFORE_VOWEL_RE.subn(r"\2\1", cur)
    if n:
        transforms.append(TextTransform("tone_before_vowel", n))

    # 4. Duplicate combining mark collapse
    cur, n = DUP_MARK_RE.subn(r"\1", cur)
    if n:
        transforms.append(TextTransform("duplicate_combining_mark", n))

    # 5. Zero-width / BOM removal
    cur, n = ZW_CHARS_RE.subn("", cur)
    if n:
        transforms.append(TextTransform("zero_width_or_bom", n))

    # 6. Space before ๆ / ฯ
    if fix_maiyamok_space:
        cur, n = SPACE_BEFORE_MAIYAMOK_RE.subn(r"\1", cur)
        if n:
            transforms.append(TextTransform("space_before_maiyamok", n))

    # 7. Double internal spaces
    if fix_double_space:
        cur, n = DOUBLE_SPACE_RE.subn(" ", cur)
        if n:
            transforms.append(TextTransform("double_space", n))

    return NormalizeResult(original=text, normalized=cur, transforms=transforms)


def detect_thai_defects(text: str, *, allow_space_before_maiyamok: bool = False) -> list[tuple[str, int]]:
    """Return list of (defect_kind, count) found in raw text without mutating it."""
    found: list[tuple[str, int]] = []
    checks = [
        ("decomposed_sara_am", DECOMPOSED_SARA_AM_RE),
        ("tone_before_vowel", TONE_BEFORE_VOWEL_RE),
        ("duplicate_combining_mark", DUP_MARK_RE),
        ("zero_width_or_bom", ZW_CHARS_RE),
        ("double_space", DOUBLE_SPACE_RE),
    ]
    if not allow_space_before_maiyamok:
        checks.append(("space_before_maiyamok", SPACE_BEFORE_MAIYAMOK_RE))
    for kind, pat in checks:
        matches = pat.findall(text)
        if matches:
            found.append((kind, len(matches)))
    return found


# Windows Thai font PUA (Private Use Area) -> standard Thai Unicode map for PDF round-trip
THAI_PUA_MAP = str.maketrans({
    "\uf700": "\u0e10", "\uf701": "\u0e34", "\uf702": "\u0e35", "\uf703": "\u0e36",
    "\uf704": "\u0e37", "\uf705": "\u0e48", "\uf706": "\u0e49", "\uf707": "\u0e4a",
    "\uf708": "\u0e4b", "\uf709": "\u0e4c", "\uf70a": "\u0e48", "\uf70b": "\u0e49",
    "\uf70c": "\u0e4a", "\uf70d": "\u0e4b", "\uf70e": "\u0e4c", "\uf70f": "\u0e0d",
    "\uf710": "\u0e31", "\uf711": "\u0e4d", "\uf712": "\u0e47", "\uf713": "\u0e48",
    "\uf714": "\u0e49", "\uf715": "\u0e4a", "\uf716": "\u0e4b", "\uf717": "\u0e4c",
    "\uf718": "\u0e38", "\uf719": "\u0e39", "\uf71a": "\u0e3a",
})


def canonical_for_roundtrip(text: str) -> str:
    """Canonicalize text for DOCX <-> PDF round-trip comparison (`ING-06`)."""
    res = text.translate(THAI_PUA_MAP)
    res = normalize_thai(res, fix_maiyamok_space=True, fix_double_space=True).normalized
    res = NBSP_RE.sub(" ", res)
    # Remove soft-hyphen and normalize dash variants
    res = res.replace("\u00ad", "")
    res = re.sub(r"[\u2010-\u2015\u2212]", "-", res)
    # Legacy Thai PDF fonts (e.g., BrowalliaNew/AngsanaNew) drop nikhahit in ำ -> ' า'
    res = res.replace("\u0e33", "\u0e32").replace("\u0e4d", "")
    # Strip spaces completely when comparing Thai+Latin stream (PDF engines vary space insertion around Thai)
    res = re.sub(r"\s+", "", res)
    return res
