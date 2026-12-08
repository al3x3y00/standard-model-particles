"""Validate schema, relational integrity, locale numbers, and physics constraints
for the Standard Model elementary particles workbook (.xlsx).
"""

from __future__ import annotations

import argparse
import math
import re
import sys
from pathlib import Path
from typing import Any

import pandas as pd

EXPECTED_SHEETS = [
    "Particles",
    "Physical_Properties",
    "Interactions_And_Sources",
]

REQUIRED_COLUMNS: dict[str, list[str]] = {
    "Particles": [
        "Particle_ID",
        "Name",
        "Symbol",
        "Category",
        "Spin_Statistics",
        "Generation",
        "Has_Antiparticle",
    ],
    "Physical_Properties": [
        "Particle_ID",
        "Mass_MeV",
        "Mass_Uncertainty_MeV",
        "Electric_Charge_e",
        "Spin",
        "Stability_Status",
        "Mean_Lifetime_s",
        "Lifetime_Value_Type",
    ],
    "Interactions_And_Sources": [
        "Interaction_Record_ID",
        "Particle_ID",
        "Interaction_Type",
        "Coupling_Charge",
        "Source_Reference",
    ],
}

ALLOWED_CATEGORIES = {"Lepton", "Quark", "Gauge Boson", "Scalar Boson"}
ALLOWED_SPIN_STATISTICS = {"Fermion", "Boson"}
ALLOWED_STABILITY_STATUS = {"Stable", "Unstable"}
ALLOWED_LIFETIME_VALUE_TYPES = {"Measured", "Lower_Bound", "Upper_Bound"}
ALLOWED_INTERACTION_TYPES = {
    "Electromagnetic",
    "Weak",
    "Strong",
    "Yukawa / Higgs",
}
INTERACTION_ID_PATTERN = re.compile(r"^INT_\d{3,}$")
PARTICLE_ID_PATTERN = re.compile(r"^[a-z0-9_]+$")


class ValidationReport:
    """Collects validation errors and non-blocking warnings."""

    def __init__(self) -> None:
        self.errors: list[str] = []
        self.warnings: list[str] = []

    def add_error(self, location: str, message: str) -> None:
        self.errors.append(f"[ERROR] {location}: {message}")

    def add_warning(self, location: str, message: str) -> None:
        self.warnings.append(f"[WARN]  {location}: {message}")

    @property
    def is_valid(self) -> bool:
        return len(self.errors) == 0


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


def parse_locale_float(
    value: Any,
    location: str,
    report: ValidationReport,
    allow_missing: bool = False,
) -> float | None:
    """Convert numeric cells or Italian/English decimal strings to float."""
    if _is_missing(value):
        if not allow_missing:
            report.add_error(location, "Valore numerico mancante o vuoto.")
        return None

    if isinstance(value, bool):
        report.add_error(location, f"Booleano non ammesso come numero: {value!r}")
        return None

    if isinstance(value, (int, float)):
        num = float(value)
        if not math.isfinite(num):
            report.add_error(location, f"Valore numerico non finito: {value!r}")
            return None
        return num

    if isinstance(value, str):
        raw = value.strip()
        if raw != value:
            report.add_warning(
                location,
                f"Spazi superflui intorno al valore numerico {value!r}; normalizzato.",
            )
        normalized = raw.replace(" ", "")
        if "," in normalized and "." in normalized:
            if normalized.rfind(",") > normalized.rfind("."):
                normalized = normalized.replace(".", "").replace(",", ".")
            else:
                normalized = normalized.replace(",", "")
        elif "," in normalized:
            normalized = normalized.replace(",", ".")

        try:
            num = float(normalized)
        except ValueError:
            report.add_error(
                location, f"Impossibile convertire in numero il valore {value!r}."
            )
            return None

        if not math.isfinite(num):
            report.add_error(location, f"Valore numerico non finito: {value!r}")
            return None

        report.add_warning(
            location,
            f"Valore salvato come testo ({value!r}) convertito in float ({num}).",
        )
        return num

    report.add_error(
        location, f"Tipo non supportato ({type(value).__name__}): {value!r}"
    )
    return None


def parse_bool_strict(value: Any, location: str, report: ValidationReport) -> bool | None:
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        norm = value.strip().lower()
        if norm == "true":
            return True
        if norm == "false":
            return False
    report.add_error(
        location, f"Valore booleano atteso (True/False), trovato {value!r}."
    )
    return None


def _clean_str(value: Any, location: str, report: ValidationReport) -> str | None:
    if _is_missing(value):
        report.add_error(location, "Campo testuale obbligatorio vuoto.")
        return None
    text = str(value)
    if text.strip() != text:
        report.add_warning(
            location, f"Spazi iniziali/finali rilevati in {value!r}; applicato strip()."
        )
    return text.strip()


def validate_workbook(xlsx_path: Path) -> tuple[bool, ValidationReport, pd.DataFrame]:
    report = ValidationReport()
    summary_rows: list[dict[str, Any]] = []

    if not xlsx_path.exists():
        report.add_error("File", f"File non trovato: {xlsx_path}")
        return False, report, pd.DataFrame()

    if xlsx_path.suffix.lower() != ".xlsx":
        report.add_warning(
            "File", f"Estensione {xlsx_path.suffix!r} diversa da .xlsx."
        )

    try:
        excel = pd.ExcelFile(xlsx_path, engine="openpyxl")
    except Exception as exc:
        report.add_error("File", f"Errore durante l'apertura del workbook: {exc}")
        return False, report, pd.DataFrame()

    sheet_names = excel.sheet_names
    for sheet in EXPECTED_SHEETS:
        if sheet not in sheet_names:
            report.add_error("Workbook", f"Foglio obbligatorio mancante: {sheet!r}.")

    extra_sheets = [s for s in sheet_names if s not in EXPECTED_SHEETS]
    if extra_sheets:
        report.add_warning(
            "Workbook", f"Fogli aggiuntivi non previsti dallo schema: {extra_sheets}"
        )

    if not report.is_valid:
        return False, report, pd.DataFrame()

    sheets: dict[str, pd.DataFrame] = {}
    for sheet in EXPECTED_SHEETS:
        df = pd.read_excel(excel, sheet_name=sheet, dtype=object)
        df = df.dropna(how="all").reset_index(drop=True)
        missing_cols = [c for c in REQUIRED_COLUMNS[sheet] if c not in df.columns]
        if missing_cols:
            report.add_error(sheet, f"Colonne obbligatorie mancanti: {missing_cols}")
        extra_cols = [c for c in df.columns if c not in REQUIRED_COLUMNS[sheet]]
        if extra_cols:
            report.add_warning(sheet, f"Colonne extra non nello schema: {extra_cols}")
        sheets[sheet] = df

    if not report.is_valid:
        return False, report, pd.DataFrame()

    df_p = sheets["Particles"]
    df_pp = sheets["Physical_Properties"]
    df_ia = sheets["Interactions_And_Sources"]

    # 1. Validate Particles
    particle_ids: set[str] = set()
    particle_meta: dict[str, dict[str, Any]] = {}

    for idx, row in df_p.iterrows():
        row_num = idx + 2
        loc = f"Particles!R{row_num}"
        pid = _clean_str(row["Particle_ID"], f"{loc}.Particle_ID", report)
        name = _clean_str(row["Name"], f"{loc}.Name", report)
        symbol = _clean_str(row["Symbol"], f"{loc}.Symbol", report)
        category = _clean_str(row["Category"], f"{loc}.Category", report)
        spin_stat = _clean_str(
            row["Spin_Statistics"], f"{loc}.Spin_Statistics", report
        )
        has_anti = parse_bool_strict(
            row["Has_Antiparticle"], f"{loc}.Has_Antiparticle", report
        )

        gen_val = None
        if not _is_missing(row["Generation"]):
            gen_float = parse_locale_float(
                row["Generation"], f"{loc}.Generation", report
            )
            if gen_float is not None:
                if not gen_float.is_integer() or gen_float not in {1.0, 2.0, 3.0}:
                    report.add_error(
                        f"{loc}.Generation",
                        f"Generazione non valida: {row['Generation']!r} (atteso 1, 2, 3 o vuoto per bosoni).",
                    )
                else:
                    gen_val = int(gen_float)

        if pid is not None:
            if not PARTICLE_ID_PATTERN.match(pid):
                report.add_error(
                    f"{loc}.Particle_ID",
                    f"ID {pid!r} non conforme a ^[a-z0-9_]+$ (tutto minuscolo, senza spazi).",
                )
            if pid in particle_ids:
                report.add_error(
                    f"{loc}.Particle_ID", f"Particle_ID duplicato in Particles: {pid!r}"
                )
            else:
                particle_ids.add(pid)
                particle_meta[pid] = {
                    "Name": name,
                    "Symbol": symbol,
                    "Category": category,
                    "Spin_Statistics": spin_stat,
                    "Generation": gen_val,
                    "Has_Antiparticle": has_anti,
                }

        if category is not None and category not in ALLOWED_CATEGORIES:
            report.add_error(
                f"{loc}.Category",
                f"Categoria non ammessa: {category!r}. Valori validi: {sorted(ALLOWED_CATEGORIES)}",
            )

        if spin_stat is not None and spin_stat not in ALLOWED_SPIN_STATISTICS:
            report.add_error(
                f"{loc}.Spin_Statistics",
                f"Spin_Statistics non ammesso: {spin_stat!r}. Valori validi: {sorted(ALLOWED_SPIN_STATISTICS)}",
            )

        if category in {"Lepton", "Quark"} and spin_stat == "Boson":
            report.add_error(
                loc, f"Incoerenza: categoria {category!r} non può avere Spin_Statistics='Boson'."
            )
        if category in {"Gauge Boson", "Scalar Boson"} and spin_stat == "Fermion":
            report.add_error(
                loc, f"Incoerenza: categoria {category!r} non può avere Spin_Statistics='Fermion'."
            )
        if category in {"Lepton", "Quark"} and gen_val is None:
            report.add_error(
                f"{loc}.Generation",
                f"La categoria {category!r} richiede Generation in {{1, 2, 3}}.",
            )

    # 2. Validate Physical_Properties
    seen_pp_ids: set[str] = set()
    phys_by_id: dict[str, dict[str, Any]] = {}

    for idx, row in df_pp.iterrows():
        row_num = idx + 2
        loc = f"Physical_Properties!R{row_num}"
        pid = _clean_str(row["Particle_ID"], f"{loc}.Particle_ID", report)
        mass = parse_locale_float(row["Mass_MeV"], f"{loc}.Mass_MeV", report)
        mass_unc = parse_locale_float(
            row["Mass_Uncertainty_MeV"], f"{loc}.Mass_Uncertainty_MeV", report
        )
        charge = parse_locale_float(
            row["Electric_Charge_e"], f"{loc}.Electric_Charge_e", report
        )
        spin = parse_locale_float(row["Spin"], f"{loc}.Spin", report)
        stability = _clean_str(
            row["Stability_Status"], f"{loc}.Stability_Status", report
        )
        lifetime = parse_locale_float(
            row["Mean_Lifetime_s"], f"{loc}.Mean_Lifetime_s", report
        )
        lifetime_type = _clean_str(
            row["Lifetime_Value_Type"], f"{loc}.Lifetime_Value_Type", report
        )

        if pid is not None:
            if pid not in particle_ids:
                report.add_error(
                    f"{loc}.Particle_ID",
                    f"Chiave esterna non valida: {pid!r} non presente in Particles.",
                )
            if pid in seen_pp_ids:
                report.add_error(
                    f"{loc}.Particle_ID",
                    f"Particle_ID duplicato in Physical_Properties: {pid!r}",
                )
            else:
                seen_pp_ids.add(pid)

        if mass is not None and mass < 0:
            report.add_error(f"{loc}.Mass_MeV", f"Massa negativa non ammessa: {mass}")

        if mass_unc is not None and mass_unc < 0:
            report.add_error(
                f"{loc}.Mass_Uncertainty_MeV",
                f"Incertezza di massa negativa non ammessa: {mass_unc}",
            )

        if spin is not None:
            if spin < 0 or not (spin * 2).is_integer():
                report.add_error(
                    f"{loc}.Spin", f"Spin non fisico (atteso intero o semi-intero >= 0): {spin}"
                )
            else:
                stat = particle_meta.get(pid or "", {}).get("Spin_Statistics")
                is_half_int = int(round(spin * 2)) % 2 == 1
                if stat == "Fermion" and not is_half_int:
                    report.add_error(
                        f"{loc}.Spin", f"Un Fermione deve avere spin semi-intero, trovato {spin}."
                    )
                if stat == "Boson" and is_half_int:
                    report.add_error(
                        f"{loc}.Spin", f"Un Bosone deve avere spin intero, trovato {spin}."
                    )

        if stability is not None and stability not in ALLOWED_STABILITY_STATUS:
            report.add_error(
                f"{loc}.Stability_Status",
                f"Stability_Status non ammesso: {stability!r}. Valori validi: {sorted(ALLOWED_STABILITY_STATUS)}",
            )

        if lifetime is not None and lifetime <= 0:
            report.add_error(
                f"{loc}.Mean_Lifetime_s",
                f"Mean_Lifetime_s deve essere > 0, trovato {lifetime}.",
            )

        if (
            lifetime_type is not None
            and lifetime_type not in ALLOWED_LIFETIME_VALUE_TYPES
        ):
            report.add_error(
                f"{loc}.Lifetime_Value_Type",
                f"Lifetime_Value_Type non ammesso: {lifetime_type!r}. Valori validi: {sorted(ALLOWED_LIFETIME_VALUE_TYPES)}",
            )

        if stability == "Stable" and lifetime_type == "Measured":
            report.add_warning(
                loc,
                "Particella marcata 'Stable' con Lifetime_Value_Type='Measured': verificare se è un limite inferiore ('Lower_Bound').",
            )

        if pid is not None:
            phys_by_id[pid] = {
                "Mass_MeV": mass,
                "Mass_Uncertainty_MeV": mass_unc,
                "Electric_Charge_e": charge,
                "Spin": spin,
                "Stability_Status": stability,
                "Mean_Lifetime_s": lifetime,
                "Lifetime_Value_Type": lifetime_type,
            }

    missing_pp = sorted(particle_ids - seen_pp_ids)
    for pid in missing_pp:
        report.add_error(
            "Physical_Properties",
            f"Particella {pid!r} presente in Particles ma assente in Physical_Properties.",
        )

    # 3. Validate Interactions_And_Sources
    seen_int_ids: set[str] = set()
    particles_with_interactions: set[str] = set()

    for idx, row in df_ia.iterrows():
        row_num = idx + 2
        loc = f"Interactions_And_Sources!R{row_num}"
        rec_id = _clean_str(
            row["Interaction_Record_ID"], f"{loc}.Interaction_Record_ID", report
        )
        pid = _clean_str(row["Particle_ID"], f"{loc}.Particle_ID", report)
        int_type = _clean_str(
            row["Interaction_Type"], f"{loc}.Interaction_Type", report
        )
        coupling = _clean_str(
            row["Coupling_Charge"], f"{loc}.Coupling_Charge", report
        )
        source = _clean_str(
            row["Source_Reference"], f"{loc}.Source_Reference", report
        )

        if rec_id is not None:
            if not INTERACTION_ID_PATTERN.match(rec_id):
                report.add_warning(
                    f"{loc}.Interaction_Record_ID",
                    f"ID {rec_id!r} non segue il formato consigliato INT_XXX.",
                )
            if rec_id in seen_int_ids:
                report.add_error(
                    f"{loc}.Interaction_Record_ID",
                    f"Interaction_Record_ID duplicato: {rec_id!r}",
                )
            else:
                seen_int_ids.add(rec_id)

        if pid is not None:
            if pid not in particle_ids:
                report.add_error(
                    f"{loc}.Particle_ID",
                    f"Chiave esterna non valida: {pid!r} non presente in Particles.",
                )
            else:
                particles_with_interactions.add(pid)

        if int_type is not None and int_type not in ALLOWED_INTERACTION_TYPES:
            report.add_error(
                f"{loc}.Interaction_Type",
                f"Interaction_Type non ammesso: {int_type!r}. Valori validi: {sorted(ALLOWED_INTERACTION_TYPES)}",
            )

        if coupling is None:
            report.add_error(f"{loc}.Coupling_Charge", "Coupling_Charge obbligatorio.")

        if source is None:
            report.add_error(f"{loc}.Source_Reference", "Source_Reference obbligatorio.")

    for pid in sorted(particle_ids - particles_with_interactions):
        report.add_warning(
            "Interactions_And_Sources",
            f"Nessuna interazione registrata per {pid!r}.",
        )

    for pid in sorted(particle_ids):
        meta = particle_meta.get(pid, {})
        phys = phys_by_id.get(pid, {})
        summary_rows.append(
            {
                "Particle_ID": pid,
                "Symbol": meta.get("Symbol"),
                "Category": meta.get("Category"),
                "Gen": meta.get("Generation"),
                "Mass_MeV": phys.get("Mass_MeV"),
                "Mass_Unc_MeV": phys.get("Mass_Uncertainty_MeV"),
                "Charge_e": phys.get("Electric_Charge_e"),
                "Stability": phys.get("Stability_Status"),
                "Mean_Lifetime_s": phys.get("Mean_Lifetime_s"),
                "Lifetime_Type": phys.get("Lifetime_Value_Type"),
            }
        )

    summary_df = pd.DataFrame(summary_rows)
    return report.is_valid, report, summary_df


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Valida il file Excel del dataset delle particelle elementari."
    )
    parser.add_argument(
        "xlsx_file",
        nargs="?",
        default="data/standard_model_particles.xlsx",
        help="Percorso del file .xlsx da validare (default: data/standard_model_particles.xlsx)",
    )
    args = parser.parse_args()

    is_valid, report, summary_df = validate_workbook(Path(args.xlsx_file))

    for warn in report.warnings:
        print(warn)
    for err in report.errors:
        print(err, file=sys.stderr)

    if not summary_df.empty:
        print("\n=== Riepilogo particelle ===")
        print(summary_df.to_string(index=False))

    if is_valid:
        print(
            f"\n[OK] Validazione superata ({len(summary_df)} particelle, {len(report.warnings)} avvisi)."
        )
        return 0

    print(
        f"\n[FAIL] Validazione fallita ({len(report.errors)} errori, {len(report.warnings)} avvisi).",
        file=sys.stderr,
    )
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
