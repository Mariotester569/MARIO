#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Ulepszony skrypt do opisywania polis ERGO HESTIA.

Co robi:
  1. Szuka PDF-ow w folderze ERGO HESTIA.
  2. Rozpoznaje dokument ERGO HESTIA nie tylko po pierwszym slabym odczycie,
     ale po kilku zrodlach: tekst PDF, OCR 1-3 stron, warianty DPI i slowa kluczowe.
  3. Wyciaga numer polisy, numer rejestracyjny, VIN, okres ochrony i dane klienta.
  4. Zmienia nazwe PDF na opisowa.
  5. Zapisuje raport TXT/JSON, a jezeli jest zainstalowany python-docx, takze DOCX.

Domyslna sciezka zgodna z logami:
  C:\\Users\\mariu\\OCR\\skany\\SKANY\\ERGO HESTIA

Uruchomienie:
  python ergo_hestia_polisy_ulepszony.py

Albo z wlasnym folderem:
  python ergo_hestia_polisy_ulepszony.py --folder "C:\\Users\\mariu\\OCR\\skany\\SKANY\\ERGO HESTIA"

Opcjonalne biblioteki zwiekszajace skutecznosc:
  pip install pymupdf pytesseract pillow python-docx

Na Windows potrzebny jest tez zainstalowany Tesseract OCR.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple


SCRIPT_VERSION = "4.0-ulepszony"
DEFAULT_FOLDER = Path(r"C:\Users\mariu\OCR\skany\SKANY\ERGO HESTIA")
OUTPUT_DIR_NAME = "_OPISY_ERGO_HESTIA"
SUPPORTED_PDF_SUFFIX = ".pdf"
MAX_PAGES_TO_READ = 3
RENDER_DPI_VALUES = (220, 300, 380)
OCR_LANGUAGES = ("pol+eng", "eng", "pol")


try:
    import fitz  # type: ignore
except Exception:  # pragma: no cover - biblioteka opcjonalna
    fitz = None  # type: ignore

try:
    import pytesseract  # type: ignore
except Exception:  # pragma: no cover - biblioteka opcjonalna
    pytesseract = None  # type: ignore

try:
    from PIL import Image  # type: ignore
except Exception:  # pragma: no cover - biblioteka opcjonalna
    Image = None  # type: ignore

try:
    from docx import Document  # type: ignore
except Exception:  # pragma: no cover - biblioteka opcjonalna
    Document = None  # type: ignore


def now() -> str:
    return time.strftime("%H:%M:%S")


def log(level: str, message: str) -> None:
    print(f"{now()} [{level}] {message}", flush=True)


def normalize_text(text: str) -> str:
    text = text.replace("\x00", " ")
    text = text.replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def strip_accents(text: str) -> str:
    decomposed = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in decomposed if not unicodedata.combining(ch))


def normalize_for_search(text: str) -> str:
    text = strip_accents(text).lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def sanitize_filename_part(value: str, max_len: int = 80) -> str:
    value = strip_accents(value)
    value = value.replace("\n", " ").replace("\r", " ")
    value = re.sub(r'[<>:"/\\|?*\x00-\x1F]', " ", value)
    value = re.sub(r"\s+", " ", value).strip(" .-_")
    if len(value) > max_len:
        value = value[:max_len].rstrip(" .-_")
    return value or "BRAK"


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path

    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    for number in range(2, 1000):
        candidate = parent / f"{stem} ({number}){suffix}"
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"Nie moge utworzyc unikalnej nazwy dla: {path}")


def safe_readable_lines(text: str) -> List[str]:
    return [line.strip() for line in text.splitlines() if line.strip()]


def compact_id(value: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", strip_accents(value).upper())


@dataclass
class TextSource:
    name: str
    text: str


@dataclass
class Candidate:
    value: str
    score: int = 0
    reasons: List[str] = field(default_factory=list)

    def add(self, points: int, reason: str) -> None:
        self.score += points
        self.reasons.append(reason)


@dataclass
class PolicyData:
    is_ergo_hestia: bool
    ergo_score: int
    ergo_reasons: List[str]
    policy_number: Optional[str] = None
    registration_number: Optional[str] = None
    registration_confirmed: bool = False
    vin: Optional[str] = None
    client_name: Optional[str] = None
    protection_period: Optional[str] = None
    source_summary: Dict[str, int] = field(default_factory=dict)
    warnings: List[str] = field(default_factory=list)
    extracted_text: str = ""


ERGO_KEYWORDS: Tuple[Tuple[str, int, str], ...] = (
    ("ergo hestia", 8, "dokladna fraza ERGO HESTIA"),
    ("ergohestia", 8, "fraza ERGOHESTIA bez spacji"),
    ("hestia", 5, "slowo HESTIA"),
    ("sopockie towarzystwo ubezpieczen", 8, "pelna nazwa STU"),
    ("stu ergo hestia", 8, "STU ERGO HESTIA"),
    ("polisa ergo", 6, "polisa ERGO"),
    ("ubezpieczen komunikacyjnych", 3, "kontekst komunikacyjny"),
    ("ubezpieczenia komunikacyjne", 3, "kontekst komunikacyjny"),
    ("twoje konto klienta", 2, "typowy tekst z dokumentu"),
    ("ogolne warunki ubezpieczenia", 2, "OWU"),
)

NEGATIVE_INSURER_KEYWORDS: Tuple[str, ...] = (
    "compensa",
    "mtu24",
    "mtu 24",
    "warta",
    "pzu",
    "link4",
    "uniqa",
    "generali",
    "allianz",
    "interrisk",
    "benefia",
    "proama",
)


def open_pdf(path: Path):
    if fitz is None:
        return None
    try:
        return fitz.open(str(path))
    except Exception as exc:
        log("WARNING", f"[{path.name}] Nie moge otworzyc PDF przez PyMuPDF: {exc}")
        return None


def extract_pdf_text(path: Path, max_pages: int = MAX_PAGES_TO_READ) -> List[TextSource]:
    sources: List[TextSource] = []
    doc = open_pdf(path)
    if doc is None:
        return sources

    try:
        page_count = min(max_pages, len(doc))
        for page_index in range(page_count):
            try:
                page = doc.load_page(page_index)
                text = normalize_text(page.get_text("text") or "")
            except Exception as exc:
                log("WARNING", f"[{path.name}] Blad odczytu tekstu strony {page_index + 1}: {exc}")
                continue

            if text:
                sources.append(TextSource(f"pdf_text_page_{page_index + 1}", text))
    finally:
        doc.close()

    return sources


def render_page_to_image(path: Path, page_index: int, dpi: int):
    if fitz is None or Image is None:
        return None

    doc = open_pdf(path)
    if doc is None:
        return None

    try:
        if page_index >= len(doc):
            return None
        page = doc.load_page(page_index)
        zoom = dpi / 72.0
        matrix = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        return image
    except Exception as exc:
        log("WARNING", f"[{path.name}] Nie moge wyrenderowac strony {page_index + 1} DPI {dpi}: {exc}")
        return None
    finally:
        doc.close()


def ocr_image(image, lang: str) -> str:
    if pytesseract is None:
        return ""

    configs = (
        "--psm 6",
        "--psm 4",
        "--psm 11",
    )
    best = ""
    for config in configs:
        try:
            text = pytesseract.image_to_string(image, lang=lang, config=config)
        except Exception:
            continue
        text = normalize_text(text or "")
        if len(text) > len(best):
            best = text
    return best


def crop_top_part(image, ratio: float = 0.62):
    width, height = image.size
    return image.crop((0, 0, width, int(height * ratio)))


def extract_ocr_text(path: Path, max_pages: int = MAX_PAGES_TO_READ) -> List[TextSource]:
    sources: List[TextSource] = []
    if fitz is None or Image is None or pytesseract is None:
        missing = []
        if fitz is None:
            missing.append("pymupdf")
        if Image is None:
            missing.append("pillow")
        if pytesseract is None:
            missing.append("pytesseract")
        log("WARNING", f"[{path.name}] OCR ograniczony - brak bibliotek: {', '.join(missing)}")
        return sources

    doc = open_pdf(path)
    page_count = 0
    if doc is not None:
        try:
            page_count = min(max_pages, len(doc))
        finally:
            doc.close()

    for page_index in range(page_count):
        for dpi in RENDER_DPI_VALUES:
            image = render_page_to_image(path, page_index, dpi)
            if image is None:
                continue

            images = (
                (f"ocr_page_{page_index + 1}_{dpi}dpi_full", image),
                (f"ocr_page_{page_index + 1}_{dpi}dpi_top", crop_top_part(image)),
            )
            for image_name, image_variant in images:
                best_text = ""
                best_lang = ""
                for lang in OCR_LANGUAGES:
                    text = ocr_image(image_variant, lang)
                    if len(text) > len(best_text):
                        best_text = text
                        best_lang = lang
                if best_text:
                    sources.append(TextSource(f"{image_name}_{best_lang}", best_text))

    return sources


def collect_text_sources(path: Path) -> List[TextSource]:
    sources = extract_pdf_text(path)
    if sources:
        combined_len = sum(len(source.text) for source in sources)
        log("INFO", f"[{path.name}] Tekst PDF: {len(sources)} zrodel, {combined_len} znakow")
    else:
        log("INFO", f"[{path.name}] Brak tekstu osadzonego w PDF - uruchamiam OCR")

    # OCR wykonujemy zawsze, jezeli biblioteki sa dostepne. To poprawia przypadki,
    # w ktorych PDF ma bledna warstwe tekstowa albo logo/naglowek jest tylko obrazem.
    ocr_sources = extract_ocr_text(path)
    if ocr_sources:
        combined_len = sum(len(source.text) for source in ocr_sources)
        log("INFO", f"[{path.name}] OCR: {len(ocr_sources)} zrodel, {combined_len} znakow")
    sources.extend(ocr_sources)
    return sources


def score_ergo_hestia(sources: Sequence[TextSource]) -> Tuple[bool, int, List[str]]:
    combined = "\n".join(source.text for source in sources)
    normalized = normalize_for_search(combined)

    score = 0
    reasons: List[str] = []

    for phrase, points, reason in ERGO_KEYWORDS:
        if phrase in normalized:
            score += points
            reasons.append(reason)

    negative_hits = [word for word in NEGATIVE_INSURER_KEYWORDS if word in normalized]
    if negative_hits and "hestia" not in normalized:
        score -= 6
        reasons.append(f"wykryto innego ubezpieczyciela: {', '.join(negative_hits)}")

    if re.search(r"\bpolisa\b", normalized) and re.search(r"\bpojazd\b|\bnr rejestracyjny\b|\bvin\b", normalized):
        score += 2
        reasons.append("polisa komunikacyjna z danymi pojazdu")

    # Odczyty OCR potrafia znieksztalcac ERGO HESTIA. Ten wariant lapie np.
    # "ER6O HESTlA", "ERGO HEST1A" albo rozbite spacje.
    compact = compact_id(combined)
    if re.search(r"ER[G6]OH[E3]ST[I1L]A", compact):
        score += 8
        reasons.append("wariant OCR frazy ERGO HESTIA")

    is_ergo = score >= 5
    return is_ergo, score, reasons


def nearby_text(text: str, match_start: int, match_end: int, radius: int = 140) -> str:
    start = max(0, match_start - radius)
    end = min(len(text), match_end + radius)
    return text[start:end]


def add_candidate(candidates: Dict[str, Candidate], value: str, points: int, reason: str) -> None:
    value = value.strip()
    if not value:
        return
    key = compact_id(value)
    if not key:
        return
    candidate = candidates.setdefault(key, Candidate(key))
    candidate.add(points, reason)


def looks_like_policy_number(value: str) -> bool:
    value = compact_id(value)
    if len(value) < 6 or len(value) > 30:
        return False
    if value.isdigit() and len(value) in (9, 10, 11):
        # Czesto NIP/REGON/PESEL, nie numer polisy.
        return False
    return bool(re.search(r"\d", value))


def extract_policy_number(text: str) -> Optional[str]:
    candidates: Dict[str, Candidate] = {}
    patterns = (
        r"(?:numer|nr)\s+(?:polisy|umowy)\s*[:\-]?\s*([A-Z0-9][A-Z0-9/.\- ]{5,35})",
        r"(?:polisa|polisy)\s*(?:nr|numer)?\s*[:\-]?\s*([A-Z0-9][A-Z0-9/.\- ]{5,35})",
        r"(?:kod|nr)\s+(?:kreskowy|barcode)\s*[:\-]?\s*([A-Z0-9][A-Z0-9/.\- ]{5,35})",
    )

    for pattern in patterns:
        for match in re.finditer(pattern, text, flags=re.IGNORECASE):
            raw = match.group(1)
            raw = re.split(r"\s{2,}|[\n\r]|(?:\bdata\b|\bokres\b|\bubezpieczaj)", raw, maxsplit=1, flags=re.IGNORECASE)[0]
            value = compact_id(raw)
            if looks_like_policy_number(value):
                add_candidate(candidates, value, 8, "w poblizu etykiety numer polisy")

    for match in re.finditer(r"\b[A-Z]{1,5}[/-]?\d{5,12}[A-Z0-9/-]{0,8}\b", strip_accents(text).upper()):
        value = compact_id(match.group(0))
        if looks_like_policy_number(value):
            context = normalize_for_search(nearby_text(text, match.start(), match.end()))
            points = 2
            if "polisa" in context or "umowa" in context:
                points += 4
            if "hestia" in context or "ergo" in context:
                points += 2
            add_candidate(candidates, value, points, "wzorzec numeru z kontekstem")

    if not candidates:
        return None

    best = sorted(candidates.values(), key=lambda item: (item.score, len(item.value)), reverse=True)[0]
    return best.value


def normalize_registration_candidate(value: str) -> str:
    value = compact_id(value)
    replacements = {
        "Ą": "A",
        "Ć": "C",
        "Ę": "E",
        "Ł": "L",
        "Ń": "N",
        "Ó": "O",
        "Ś": "S",
        "Ź": "Z",
        "Ż": "Z",
    }
    for old, new in replacements.items():
        value = value.replace(old, new)
    return value


def registration_variants(value: str) -> Iterable[str]:
    value = normalize_registration_candidate(value)
    if not value:
        return []

    variants = {value}
    ambiguous = {
        "S": ("5",),
        "5": ("S",),
        "B": ("8",),
        "8": ("B",),
        "I": ("1", "8"),
        "L": ("1",),
        "O": ("0",),
        "0": ("O",),
        "Z": ("2",),
        "2": ("Z",),
    }

    for index, char in enumerate(value):
        for replacement in ambiguous.get(char, ()):
            variants.add(value[:index] + replacement + value[index + 1 :])

    # Najwazniejszy przypadek z logow: OCR potrafi zwrocic EPJ58IV,
    # a prawidlowa tablica to EPJ58HV. Dodajemy wariant I/H w czesci koncowej.
    for index, char in enumerate(value):
        if index >= 3 and char == "I":
            variants.add(value[:index] + "H" + value[index + 1 :])
        if index >= 3 and char == "H":
            variants.add(value[:index] + "I" + value[index + 1 :])

    return variants


def plate_shape_score(value: str) -> int:
    value = normalize_registration_candidate(value)
    if len(value) < 5 or len(value) > 8:
        return -10
    if not re.match(r"^[A-Z]{2,3}[A-Z0-9]{3,5}$", value):
        return -8
    if not any(char.isdigit() for char in value[2:]):
        return -5
    if re.match(r"^[A-Z]{3}\d{2}[A-Z]{2}$", value):
        # Np. EPJ58HV - typowy samochodowy uklad 3 litery + 2 cyfry + 2 litery.
        return 7
    if re.match(r"^[A-Z]{2}\d{4,5}$", value):
        return 5
    if re.match(r"^[A-Z]{3}\d{3,4}$", value):
        return 5
    if re.match(r"^[A-Z]{2}\d[A-Z0-9]{3,4}$", value):
        return 4
    return 1


def extract_registration_number(text: str) -> Tuple[Optional[str], bool, List[str]]:
    candidates: Dict[str, Candidate] = {}
    text_upper = strip_accents(text).upper()

    labelled_patterns = (
        r"(?:NR|NUMER)\s+REJ(?:ESTRACYJNY|\.?)\s*[:\-]?\s*([A-Z0-9 \-]{5,12})",
        r"REJESTRACYJNY\s*[:\-]?\s*([A-Z0-9 \-]{5,12})",
        r"REJ\.\s*[:\-]?\s*([A-Z0-9 \-]{5,12})",
        r"TABLIC(?:A|Y)\s*[:\-]?\s*([A-Z0-9 \-]{5,12})",
    )

    for pattern in labelled_patterns:
        for match in re.finditer(pattern, text_upper):
            raw = match.group(1)
            raw = re.split(r"\s{2,}|[\n\r]|VIN|MARKA|MODEL|ROK", raw, maxsplit=1)[0]
            base = normalize_registration_candidate(raw)
            for variant in registration_variants(base):
                shape = plate_shape_score(variant)
                if shape > 0:
                    add_candidate(candidates, variant, 12 + shape, "etykieta numeru rejestracyjnego")

    # Dodatkowe glosowanie ze wszystkich wygladajacych jak tablica fragmentow.
    for match in re.finditer(r"\b[A-Z]{1,3}[ -]?[A-Z0-9]{3,6}\b", text_upper):
        raw = match.group(0)
        base = normalize_registration_candidate(raw)
        if base in {"POLISA", "HESTIA", "ERGO", "MARKA", "MODEL", "SERIA"}:
            continue
        context = normalize_for_search(nearby_text(text, match.start(), match.end()))
        for variant in registration_variants(base):
            shape = plate_shape_score(variant)
            if shape <= 0:
                continue
            points = shape
            reason = "kandydat wyglada jak tablica"
            if any(word in context for word in ("rejestracyjny", "rejestracja", "pojazd", "marka", "model", "vin")):
                points += 5
                reason = "kandydat tablicy w kontekscie pojazdu"
            if "komunikacyjne" in context:
                points += 2
            add_candidate(candidates, variant, points, reason)

    if not candidates:
        return None, False, []

    ranked = sorted(candidates.values(), key=lambda item: (item.score, plate_shape_score(item.value)), reverse=True)
    best = ranked[0]
    second_score = ranked[1].score if len(ranked) > 1 else 0

    confirmed = best.score >= 14 and (best.score - second_score >= 2 or best.score >= 20)
    reasons = best.reasons + [f"wynik={best.score}", f"drugi_wynik={second_score}"]
    return best.value, confirmed, reasons


def extract_vin(text: str) -> Optional[str]:
    text_upper = strip_accents(text).upper()
    for match in re.finditer(r"\b[A-HJ-NPR-Z0-9]{17}\b", text_upper):
        value = match.group(0)
        context = normalize_for_search(nearby_text(text, match.start(), match.end()))
        if "vin" in context or "nadwozia" in context or "pojazd" in context:
            return value
    return None


def extract_protection_period(text: str) -> Optional[str]:
    patterns = (
        r"(?:okres\s+(?:ochrony|ubezpieczenia)|od\s+dnia)\s*[:\-]?\s*(\d{1,2}[.\-/]\d{1,2}[.\-/]\d{4})\s*(?:do|-|–)\s*(\d{1,2}[.\-/]\d{1,2}[.\-/]\d{4})",
        r"\b(\d{1,2}[.\-/]\d{1,2}[.\-/]\d{4})\s*(?:do|-|–)\s*(\d{1,2}[.\-/]\d{1,2}[.\-/]\d{4})\b",
    )
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return f"{match.group(1)} - {match.group(2)}"
    return None


def extract_client_name(text: str) -> Optional[str]:
    lines = safe_readable_lines(text)
    labels = (
        "ubezpieczajacy",
        "ubezpieczajacy",
        "ubezpieczony",
        "wlasciciel",
        "posiadacz pojazdu",
    )

    for index, line in enumerate(lines):
        normalized = normalize_for_search(line)
        if not any(label in normalized for label in labels):
            continue

        after_colon = re.split(r"[:\-]", line, maxsplit=1)
        if len(after_colon) == 2:
            candidate = cleanup_name(after_colon[1])
            if candidate:
                return candidate

        for next_line in lines[index + 1 : index + 4]:
            candidate = cleanup_name(next_line)
            if candidate:
                return candidate

    return None


def cleanup_name(value: str) -> Optional[str]:
    value = value.strip()
    value = re.split(
        r"\b(?:adres|pesel|regon|nip|telefon|email|pojazd|marka|model|vin|nr)\b",
        value,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    value = re.sub(r"\s{2,}", " ", value).strip(" :;-")
    if len(value) < 4:
        return None
    if re.search(r"\d{4,}", value):
        return None
    if len(value) > 80:
        value = value[:80].rstrip()
    return value


def choose_best_text(sources: Sequence[TextSource]) -> str:
    if not sources:
        return ""
    sorted_sources = sorted(sources, key=lambda source: len(source.text), reverse=True)
    combined = "\n\n".join(source.text for source in sorted_sources[:8])
    return normalize_text(combined)


def parse_policy(path: Path, sources: Sequence[TextSource]) -> PolicyData:
    combined_text = choose_best_text(sources)
    is_ergo, ergo_score, ergo_reasons = score_ergo_hestia(sources)

    data = PolicyData(
        is_ergo_hestia=is_ergo,
        ergo_score=ergo_score,
        ergo_reasons=ergo_reasons,
        source_summary={source.name: len(source.text) for source in sources},
        extracted_text=combined_text,
    )

    if not sources:
        data.warnings.append("Nie udalo sie odczytac tekstu z PDF. Sprawdz instalacje PyMuPDF/Tesseract.")
        return data

    data.policy_number = extract_policy_number(combined_text)
    reg, confirmed, reg_reasons = extract_registration_number(combined_text)
    data.registration_number = reg
    data.registration_confirmed = confirmed
    if reg and not confirmed:
        data.warnings.append(f"Numer rejestracyjny {reg} nie zostal wystarczajaco potwierdzony i nie trafi do nazwy.")
    if reg_reasons:
        data.warnings.append("Glosowanie tablicy: " + "; ".join(reg_reasons[:6]))

    data.vin = extract_vin(combined_text)
    data.client_name = extract_client_name(combined_text)
    data.protection_period = extract_protection_period(combined_text)

    if not data.policy_number:
        data.warnings.append("Nie znaleziono pewnego numeru polisy.")
    if not data.client_name:
        data.warnings.append("Nie znaleziono pewnej nazwy klienta/ubezpieczajacego.")
    return data


def build_pdf_name(original: Path, data: PolicyData) -> str:
    parts = ["ERGO HESTIA"]
    if data.policy_number:
        parts.append(f"POLISA {data.policy_number}")
    else:
        parts.append("POLISA DO SPRAWDZENIA")

    if data.registration_number and data.registration_confirmed:
        parts.append(data.registration_number)

    if data.client_name:
        parts.append(sanitize_filename_part(data.client_name, 45))

    if data.protection_period:
        period = data.protection_period.replace("/", ".").replace(" - ", "-")
        parts.append(sanitize_filename_part(period, 25))

    if not data.policy_number and not data.registration_confirmed:
        parts.append(sanitize_filename_part(original.stem, 25))

    filename = " - ".join(sanitize_filename_part(part, 90) for part in parts)
    filename = re.sub(r"\s+", " ", filename).strip()
    return f"{filename}.pdf"


def write_txt_report(report_path: Path, original_name: str, final_name: str, data: PolicyData) -> None:
    lines = [
        f"Skrypt: ERGO HESTIA {SCRIPT_VERSION}",
        f"Plik wejsciowy: {original_name}",
        f"Plik wynikowy: {final_name}",
        "",
        f"Czy ERGO HESTIA: {'TAK' if data.is_ergo_hestia else 'NIE'}",
        f"Wynik ERGO: {data.ergo_score}",
        "Powody ERGO: " + ("; ".join(data.ergo_reasons) if data.ergo_reasons else "brak"),
        "",
        f"Numer polisy: {data.policy_number or 'BRAK'}",
        f"Numer rejestracyjny: {data.registration_number or 'BRAK'}",
        f"Rejestracja potwierdzona: {'TAK' if data.registration_confirmed else 'NIE'}",
        f"VIN: {data.vin or 'BRAK'}",
        f"Klient/ubezpieczajacy: {data.client_name or 'BRAK'}",
        f"Okres ochrony: {data.protection_period or 'BRAK'}",
        "",
        "Ostrzezenia:",
    ]
    if data.warnings:
        lines.extend(f" - {warning}" for warning in data.warnings)
    else:
        lines.append(" - brak")

    lines.extend(["", "Zrodla tekstu:"])
    for name, length in data.source_summary.items():
        lines.append(f" - {name}: {length} znakow")

    lines.extend(["", "=== TEKST OCR / PDF ===", data.extracted_text])
    report_path.write_text("\n".join(lines), encoding="utf-8")


def write_json_report(report_path: Path, original_name: str, final_name: str, data: PolicyData) -> None:
    payload = {
        "script_version": SCRIPT_VERSION,
        "original_name": original_name,
        "final_name": final_name,
        "is_ergo_hestia": data.is_ergo_hestia,
        "ergo_score": data.ergo_score,
        "ergo_reasons": data.ergo_reasons,
        "policy_number": data.policy_number,
        "registration_number": data.registration_number,
        "registration_confirmed": data.registration_confirmed,
        "vin": data.vin,
        "client_name": data.client_name,
        "protection_period": data.protection_period,
        "warnings": data.warnings,
        "source_summary": data.source_summary,
    }
    report_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def write_docx_report(report_path: Path, original_name: str, final_name: str, data: PolicyData) -> bool:
    if Document is None:
        return False

    document = Document()
    document.add_heading("Opis polisy ERGO HESTIA", level=1)
    document.add_paragraph(f"Skrypt: ERGO HESTIA {SCRIPT_VERSION}")
    document.add_paragraph(f"Plik wejsciowy: {original_name}")
    document.add_paragraph(f"Plik wynikowy: {final_name}")

    document.add_heading("Dane wykryte", level=2)
    table = document.add_table(rows=0, cols=2)
    fields = [
        ("Czy ERGO HESTIA", "TAK" if data.is_ergo_hestia else "NIE"),
        ("Wynik ERGO", str(data.ergo_score)),
        ("Numer polisy", data.policy_number or "BRAK"),
        ("Numer rejestracyjny", data.registration_number or "BRAK"),
        ("Rejestracja potwierdzona", "TAK" if data.registration_confirmed else "NIE"),
        ("VIN", data.vin or "BRAK"),
        ("Klient/ubezpieczajacy", data.client_name or "BRAK"),
        ("Okres ochrony", data.protection_period or "BRAK"),
    ]
    for key, value in fields:
        row = table.add_row().cells
        row[0].text = key
        row[1].text = value

    document.add_heading("Powody i ostrzezenia", level=2)
    for reason in data.ergo_reasons or ["brak"]:
        document.add_paragraph(reason, style="List Bullet")
    for warning in data.warnings or ["brak ostrzezen"]:
        document.add_paragraph(warning, style="List Bullet")

    document.add_heading("Tekst OCR / PDF", level=2)
    text = data.extracted_text[:60000] if data.extracted_text else "BRAK TEKSTU"
    document.add_paragraph(text)

    document.save(str(report_path))
    return True


def process_pdf(path: Path, output_dir: Path, dry_run: bool = False, make_docx: bool = True) -> Tuple[str, Optional[Path]]:
    log("INFO", f"[{path.name}] === START ===")
    started = time.time()

    sources = collect_text_sources(path)
    data = parse_policy(path, sources)

    if not data.is_ergo_hestia:
        log("WARNING", f"[{path.name}] Pomijam - nie potwierdzono ERGO HESTIA (wynik {data.ergo_score}).")
        if data.ergo_reasons:
            log("WARNING", f"[{path.name}] Powody: {'; '.join(data.ergo_reasons)}")
        final_name = path.name
        report_stem = sanitize_filename_part(path.stem, 80)
        write_txt_report(output_dir / f"{report_stem} - NIE_ERGO.txt", path.name, final_name, data)
        write_json_report(output_dir / f"{report_stem} - NIE_ERGO.json", path.name, final_name, data)
        return "skipped_not_ergo", None

    new_name = build_pdf_name(path, data)
    target = unique_path(path.with_name(new_name))

    if dry_run:
        log("INFO", f"[{path.name}] DRY RUN: nowa nazwa bylaby: {target.name}")
        final_path = path
        final_name = target.name
    else:
        if target.name != path.name:
            shutil.move(str(path), str(target))
            log("INFO", f"[{path.name}] Zmieniono nazwe na: {target.name}")
            final_path = target
            final_name = target.name
        else:
            log("INFO", f"[{path.name}] Nazwa juz poprawna.")
            final_path = path
            final_name = path.name

    report_stem = sanitize_filename_part(final_path.stem, 120)
    write_txt_report(output_dir / f"{report_stem}.txt", path.name, final_name, data)
    write_json_report(output_dir / f"{report_stem}.json", path.name, final_name, data)
    if make_docx:
        if write_docx_report(output_dir / f"{report_stem}.docx", path.name, final_name, data):
            log("INFO", f"[{final_name}] Zapisano DOCX z opisem.")
        else:
            log("WARNING", f"[{final_name}] Brak python-docx - zapisano TXT/JSON zamiast DOCX.")

    elapsed = time.time() - started
    log("INFO", f"[{final_name}] === KONIEC: {elapsed:.1f}s ===")
    return "processed", final_path


def list_pdfs(folder: Path) -> List[Path]:
    if not folder.exists():
        folder.mkdir(parents=True, exist_ok=True)
        log("WARNING", f"Folder nie istnial, zostal utworzony: {folder}")
        return []

    return sorted(
        [
            entry
            for entry in folder.iterdir()
            if entry.is_file()
            and entry.suffix.lower() == SUPPORTED_PDF_SUFFIX
            and not entry.name.startswith("~$")
        ],
        key=lambda item: item.name.lower(),
    )


def print_environment_info() -> None:
    log("INFO", f"SKRYPT ERGO HESTIA - WERSJA {SCRIPT_VERSION}")
    log("INFO", f"Python: {sys.version.split()[0]}")
    log("INFO", f"PyMuPDF: {'OK' if fitz is not None else 'BRAK'}")
    log("INFO", f"Pillow: {'OK' if Image is not None else 'BRAK'}")
    log("INFO", f"pytesseract: {'OK' if pytesseract is not None else 'BRAK'}")
    log("INFO", f"python-docx: {'OK' if Document is not None else 'BRAK'}")


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Ulepszone opisywanie polis ERGO HESTIA.")
    parser.add_argument(
        "--folder",
        default=os.environ.get("ERGO_HESTIA_FOLDER", str(DEFAULT_FOLDER)),
        help="Folder z PDF-ami ERGO HESTIA.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Nie zmieniaj nazw plikow, tylko pokaz co zostaloby zrobione.",
    )
    parser.add_argument(
        "--no-docx",
        action="store_true",
        help="Nie tworz raportow DOCX.",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    folder = Path(args.folder)

    print_environment_info()
    log("INFO", f"Folder PDF: {folder}")

    output_dir = folder / OUTPUT_DIR_NAME
    output_dir.mkdir(parents=True, exist_ok=True)

    pdfs = list_pdfs(folder)
    log("INFO", f"Znaleziono PDF: {len(pdfs)}")
    if not pdfs:
        log("INFO", "Brak plikow PDF do przetworzenia.")
        return 0

    stats = {
        "processed": 0,
        "skipped_not_ergo": 0,
        "errors": 0,
    }

    for pdf_path in pdfs:
        try:
            status, _ = process_pdf(
                pdf_path,
                output_dir=output_dir,
                dry_run=bool(args.dry_run),
                make_docx=not bool(args.no_docx),
            )
            stats[status] = stats.get(status, 0) + 1
        except Exception as exc:
            stats["errors"] += 1
            log("ERROR", f"[{pdf_path.name}] Blad krytyczny: {exc}")

    log("INFO", "=" * 70)
    log("INFO", "PODSUMOWANIE ERGO HESTIA")
    log("INFO", f"Przetworzone i opisane: {stats['processed']}")
    log("INFO", f"Pominiete jako nie-ERGO: {stats['skipped_not_ergo']}")
    log("INFO", f"Bledy krytyczne: {stats['errors']}")
    log("INFO", f"Raporty: {output_dir}")
    log("INFO", "=" * 70)

    return 1 if stats["errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
