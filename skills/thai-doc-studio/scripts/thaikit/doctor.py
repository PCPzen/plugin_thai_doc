"""Environment diagnostic tool (`thaikit doctor`) — v4.0."""
from __future__ import annotations

import importlib.util
import os
import platform
import shutil
import tempfile
from dataclasses import asdict, dataclass, field
from pathlib import Path


@dataclass
class DoctorReport:
    os_name: str
    python_version: str
    packages: dict[str, bool]
    word_exe: str | None
    soffice_exe: str | None
    render_backend: str  # word-com | libreoffice | none
    svg_renderer: str  # playwright | cairosvg | resvg | svg-only
    sarabun_fonts: list[str]
    has_true_sarabun: bool
    temp_writable: bool = True
    word_thai_proofing_hint: str = ""
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


def find_word_exe() -> str | None:
    if platform.system() != "Windows":
        return None
    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return shutil.which("WINWORD.EXE")


def find_soffice_exe() -> str | None:
    hit = shutil.which("soffice") or shutil.which("libreoffice")
    if hit:
        return hit
    if platform.system() == "Windows":
        for p in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if os.path.exists(p):
                return p
    return None


def detect_svg_renderer() -> str:
    if importlib.util.find_spec("playwright"):
        return "playwright"
    if importlib.util.find_spec("cairosvg"):
        return "cairosvg"
    if shutil.which("resvg"):
        return "resvg"
    return "svg-only"


def detect_word_thai_proofing(word_exe: str | None) -> str:
    """Check whether Office Thai proofing (1054) directory exists next to WINWORD.EXE."""
    if not word_exe or platform.system() != "Windows":
        return ""
    office_dir = Path(word_exe).parent
    thai_dir = office_dir / "1054"
    if thai_dir.exists():
        return "installed (1054)"
    return "missing (en-us only -> recommend `thaikit fix --thai-wrap`)"


def find_sarabun_fonts() -> list[str]:
    found: list[str] = []
    dirs: list[Path] = []
    if platform.system() == "Windows":
        dirs.append(Path(r"C:\Windows\Fonts"))
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
    else:
        dirs.extend([
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".local" / "share" / "fonts",
            Path("/Library/Fonts"),
            Path.home() / "Library" / "Fonts",
        ])
    for d in dirs:
        if not d.exists():
            continue
        try:
            for item in d.rglob("*"):
                if item.is_file() and item.suffix.lower() in {".ttf", ".otf", ".ttc"}:
                    low = item.name.lower()
                    if "sarabun" in low:
                        found.append(str(item))
        except OSError:
            continue
    return sorted(set(found))


def _check_temp_writable() -> bool:
    try:
        with tempfile.NamedTemporaryFile(prefix="thaikit_doc_", delete=True) as fp:
            fp.write(b"ok")
        return True
    except OSError:
        return False


def run_doctor() -> DoctorReport:
    pkgs = {
        name: bool(importlib.util.find_spec(name))
        for name in ("docx", "lxml", "fitz", "PIL", "yaml")
    }
    word_exe = find_word_exe()
    soffice_exe = find_soffice_exe()
    if word_exe:
        backend = "word-com"
    elif soffice_exe:
        backend = "libreoffice"
    else:
        backend = "none"

    svg_renderer = detect_svg_renderer()
    thai_proofing = detect_word_thai_proofing(word_exe)
    temp_ok = _check_temp_writable()

    fonts = find_sarabun_fonts()
    has_true = any("thsarabun" in Path(f).name.lower() for f in fonts)
    warnings: list[str] = []
    for k, ok in pkgs.items():
        if not ok:
            warnings.append(f"Missing Python package: {k}")
    if backend == "none":
        warnings.append("No DOCX->PDF render backend found (install Microsoft Word or LibreOffice)")
    if not has_true:
        if fonts:
            warnings.append("Only substitute Sarabun found; TH Sarabun New / TH SarabunPSK missing (FNT-05 will be PARTIAL)")
        else:
            warnings.append("TH Sarabun New / TH SarabunPSK not installed on this OS; rendered PDF will substitute fonts (FNT-05 PARTIAL)")
    if thai_proofing.startswith("missing"):
        warnings.append("Word Thai Proofing Tools (1054) not detected; use `thaikit fix --thai-wrap` to prevent mid-word Thai breaks")
    if svg_renderer == "svg-only":
        warnings.append("No SVG->PNG renderer (playwright/cairosvg/resvg); `thaikit diagram` will export SVG only")
    if not temp_ok:
        warnings.append("System temp directory is not writable")

    return DoctorReport(
        os_name=f"{platform.system()} {platform.release()}",
        python_version=platform.python_version(),
        packages=pkgs,
        word_exe=word_exe,
        soffice_exe=soffice_exe,
        render_backend=backend,
        svg_renderer=svg_renderer,
        sarabun_fonts=fonts,
        has_true_sarabun=has_true,
        temp_writable=temp_ok,
        word_thai_proofing_hint=thai_proofing,
        warnings=warnings,
    )


def format_doctor_report(rep: DoctorReport) -> str:
    lines = [
        "=== THAIKIT DOCTOR (v4.0) ===",
        f"OS             : {rep.os_name}",
        f"Python         : {rep.python_version}",
        f"Packages       : " + ", ".join(f"{k}={'OK' if v else 'MISSING'}" for k, v in rep.packages.items()),
        f"Render Backend : {rep.render_backend} (Word={rep.word_exe or 'none'}, LO={rep.soffice_exe or 'none'})",
        f"SVG Renderer   : {rep.svg_renderer}",
        f"Thai Sarabun   : {'INSTALLED (True)' if rep.has_true_sarabun else 'NOT INSTALLED'} ({len(rep.sarabun_fonts)} files)",
        f"Temp Writable  : {'OK' if rep.temp_writable else 'FAILED'}",
    ]
    if rep.word_thai_proofing_hint:
        lines.append(f"Word Thai Proof: {rep.word_thai_proofing_hint}")
    if rep.sarabun_fonts:
        for f in rep.sarabun_fonts[:6]:
            lines.append(f"  - {f}")
    if rep.warnings:
        lines.append("Warnings:")
        for w in rep.warnings:
            lines.append(f"  [!] {w}")
    return "\n".join(lines)
