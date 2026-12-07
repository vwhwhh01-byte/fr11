"""Synthetic Algerian checkout-data generator based on the supplied reference bot.

This module only creates local test rows. It does not perform network requests.
"""
from __future__ import annotations

import csv
import random
from pathlib import Path

DATA_DIR = Path(__file__).resolve().parent / "data_generator"


def _read_bilingual(path: Path) -> list[tuple[str, str]]:
    with path.open("r", encoding="utf-8", newline="") as handle:
        reader = csv.reader(handle)
        next(reader, None)
        return [(row[0].strip(), row[1].strip()) for row in reader
                if len(row) == 2 and row[0].strip() and row[1].strip()]


class AlgerianDataGenerator:
    def __init__(self, data_dir: Path | str = DATA_DIR, rng=None):
        self.data_dir = Path(data_dir)
        self.rng = rng or random.Random()
        self.names = _read_bilingual(self.data_dir / "names_full_dataset.csv")
        self.surnames = _read_bilingual(self.data_dir / "surnames_full_dataset.csv")
        with (self.data_dir / "algeria_cities.csv").open("r", encoding="utf-8", newline="") as handle:
            self.cities = list(csv.DictReader(handle))
        if not self.names or not self.surnames or not self.cities:
            raise ValueError("Generator datasets are missing or empty")
        required = {"commune_name_ascii", "wilaya_name_ascii", "wilaya_code"}
        if not required.issubset(self.cities[0]):
            raise ValueError("Algeria cities dataset has an unexpected header")

    def generate_phone(self) -> str:
        # Same format and prefixes as the supplied reference bot.
        return self.rng.choice(("06", "05", "07")) + "".join(
            self.rng.choices("0123456789", k=8)
        )

    def generate_row(self, detailed: bool = False) -> dict[str, str]:
        language = self.rng.choice(("arabic", "latin"))
        col = 1 if language == "arabic" else 0
        first = self.rng.choice(self.names)[col]
        surname = self.rng.choice(self.surnames)[col]
        # Select one complete source row: Commune and Wilaya therefore remain paired.
        city = self.rng.choice(self.cities)
        commune = city["commune_name_ascii"].strip()
        wilaya = city["wilaya_name_ascii"].strip()
        if not commune or not wilaya:
            raise ValueError("Selected city row has an empty Commune/Wilaya")
        row = {
            "name": f"{first} {surname}",
            "phone": self.generate_phone(),
            "wilaya": wilaya,
            "commune": commune,
        }
        if detailed:
            # Aliases are only hints for matching the language used by the store's
            # rendered dropdown. The canonical Latin values remain unchanged.
            row.update({
                "wilaya_ar": (city.get("wilaya_name") or "").strip(),
                "commune_ar": (city.get("commune_name") or "").strip(),
                "wilaya_code": (city.get("wilaya_code") or "").strip(),
                "commune_id": (city.get("id") or "").strip(),
                "_auto": True,
            })
        return row

    def generate_rows(self, count: int, detailed: bool = False) -> list[dict[str, str]]:
        if count < 1:
            raise ValueError("count must be at least 1")
        rows: list[dict[str, str]] = []
        seen_phones: set[str] = set()
        seen_signatures: set[tuple[str, ...]] = set()
        max_generation_attempts = max(1000, count * 100)
        attempts = 0
        while len(rows) < count and attempts < max_generation_attempts:
            attempts += 1
            row = self.generate_row(detailed=detailed)
            phone = str(row.get("phone", "")).strip()
            signature = tuple(str(row.get(k, "")).strip().casefold() for k in ("name", "phone", "wilaya", "commune"))
            if not phone or phone in seen_phones or signature in seen_signatures:
                continue
            seen_phones.add(phone)
            seen_signatures.add(signature)
            rows.append(row)
        if len(rows) != count:
            raise RuntimeError(
                f"Could generate only {len(rows)} unique rows out of {count}; "
                "the generator ran out of unique combinations."
            )
        return rows
