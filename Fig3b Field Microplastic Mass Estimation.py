#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Recalculate the morphology-based agricultural-soil microplastic mass estimates.

Default input:
    Supplementary Data/Data S3-Morphology-based field microplastic mass estimates.xlsx

The script recalculates particle-size-bin mass contributions, aggregates them to
sampling-condition level, calculates one median per study, and reproduces the
study-level P10, P50, and P90 reported in Data S3.

Run from the repository root:
    python "Fig3b Field Microplastic Mass Estimation.py"

Optional paths:
    python "Fig3b Field Microplastic Mass Estimation.py" --input "path/to/Data S3.xlsx" --outdir "Fig3b_recalculated"

Dependencies:
    pandas, numpy, openpyxl
"""
from __future__ import annotations

import argparse
import ast
import math
from pathlib import Path

import numpy as np
import pandas as pd


# Geometric assumptions documented in the Geometry Parameters worksheet of Data S3.
FILM_THICKNESS_MM = 0.01006
FRAGMENT_THICKNESS_MM = 0.02986
FIBER_DIAMETER_MM = 0.01990
DENSITY_G_CM3 = 1.0

# Current published Data S3 worksheet names. Older underscore-style names are
# accepted as aliases to make the script usable with archived workbook versions.
SHEET_ALIASES = {
    "bins": ["Particle Bin Conversions", "Particle_Bin_Conversions"],
    "conditions": ["Condition Level Estimates", "Condition_Level_Estimates"],
    "studies": ["Study Level Reference", "Study_Level_Reference"],
    "statistics": ["Field Reference Statistics", "Field_Reference_Statistics"],
}


def resolve_sheet(xls: pd.ExcelFile, key: str) -> str:
    for candidate in SHEET_ALIASES[key]:
        if candidate in xls.sheet_names:
            return candidate
    raise ValueError(
        f"Could not find the '{key}' worksheet. Expected one of "
        f"{SHEET_ALIASES[key]}; available sheets: {xls.sheet_names}"
    )


def particle_mass_contributions(row: pd.Series) -> tuple[float, float, float, float]:
    """Return film, fiber, fragment, and spherical-proxy mass contributions."""
    n = float(row["Particle_Abundance_items_per_kg"])
    d = float(row["Representative_Size_mm"])
    shares = ast.literal_eval(row["Morphology_Proportions"])

    film_share = float(shares.get("film", 0.0))
    fragment_share = float(shares.get("fragment", 0.0))
    fiber_share = float(shares.get("fiber", 0.0))
    spherical_share = sum(
        float(shares.get(name, 0.0))
        for name in ("bead", "sphere", "pellet", "foam")
    )

    film = n * film_share * (d**2 / 2.0) * FILM_THICKNESS_MM * DENSITY_G_CM3
    fragment = n * fragment_share * (d**2 / 2.0) * FRAGMENT_THICKNESS_MM * DENSITY_G_CM3
    fiber = n * fiber_share * math.pi * (FIBER_DIAMETER_MM / 2.0) ** 2 * d * DENSITY_G_CM3
    spherical = n * spherical_share * math.pi * d**3 / 6.0 * DENSITY_G_CM3

    return film, fiber, fragment, spherical


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    repo_root = Path(__file__).resolve().parent
    default_input = (
        repo_root
        / "Supplementary Data"
        / "Data S3-Morphology-based field microplastic mass estimates.xlsx"
    )
    parser.add_argument("--input", type=Path, default=default_input,
                        help="Data S3 workbook; defaults to the Supplementary Data folder.")
    parser.add_argument("--outdir", type=Path, default=repo_root / "Fig3b_recalculated",
                        help="Directory for recalculated CSV outputs.")
    args = parser.parse_args()

    src = args.input.expanduser().resolve()
    out = args.outdir.expanduser().resolve()
    if not src.is_file():
        parser.error(
            f"Input workbook not found: {src}. Check the file name and Supplementary Data folder."
        )
    out.mkdir(parents=True, exist_ok=True)

    xls = pd.ExcelFile(src)
    bins = pd.read_excel(src, sheet_name=resolve_sheet(xls, "bins"))
    condition_reference = pd.read_excel(src, sheet_name=resolve_sheet(xls, "conditions"))
    study_reference = pd.read_excel(src, sheet_name=resolve_sheet(xls, "studies"))
    statistics_reference = pd.read_excel(src, sheet_name=resolve_sheet(xls, "statistics"))

    # Validate the expected source population before recalculation.
    if len(bins) != 156 or bins["Study_ID"].nunique() != 13:
        raise ValueError(
            f"Unexpected particle-bin population: {len(bins)} bins from "
            f"{bins['Study_ID'].nunique()} studies; expected 156 bins from 13 studies."
        )
    if len(condition_reference) != 41 or condition_reference["Study_ID"].nunique() != 13:
        raise ValueError(
            f"Unexpected condition-level population: {len(condition_reference)} conditions; "
            "expected 41 conditions from 13 studies."
        )
    if len(study_reference) != 13 or study_reference["Study_ID"].nunique() != 13:
        raise ValueError("Study Level Reference must contain 13 unique studies.")

    recalculated = bins.copy()
    contributions = recalculated.apply(
        particle_mass_contributions, axis=1, result_type="expand"
    )
    contributions.columns = [
        "Film_Recalculated",
        "Fiber_Recalculated",
        "Fragment_Recalculated",
        "Spherical_Recalculated",
    ]
    recalculated = pd.concat([recalculated, contributions], axis=1)
    recalculated["Recalculated_Total_mg_per_kg"] = recalculated[
        [
            "Film_Recalculated",
            "Fiber_Recalculated",
            "Fragment_Recalculated",
            "Spherical_Recalculated",
        ]
    ].sum(axis=1)

    # Compare each recalculated morphology contribution with the values in Data S3.
    comparisons = [
        ("Film_Recalculated", "Film_Mass_Contribution_mg_per_kg"),
        ("Fiber_Recalculated", "Fiber_Mass_Contribution_mg_per_kg"),
        ("Fragment_Recalculated", "Fragment_Mass_Contribution_mg_per_kg"),
        (
            "Spherical_Recalculated",
            "Spherical_Particle_Mass_Contribution_mg_per_kg",
        ),
        (
            "Recalculated_Total_mg_per_kg",
            "Morphology_Corrected_Total_mg_per_kg",
        ),
    ]
    for calculated_column, source_column in comparisons:
        if source_column not in recalculated.columns:
            raise ValueError(f"Data S3 is missing required column: {source_column}")
        if not np.allclose(
            recalculated[calculated_column],
            recalculated[source_column],
            rtol=1e-8,
            atol=1e-10,
            equal_nan=False,
        ):
            raise ValueError(
                f"Recalculated values do not match Data S3: {calculated_column}"
            )

    # Aggregate particle-size bins to sampling-condition level.
    conditions = recalculated.groupby(
        ["Study_ID", "Condition_ID", "Condition_Description"],
        as_index=False,
        dropna=False,
    ).agg(
        Number_of_Size_Bins=("Original_Size_Bin", "size"),
        Particle_Abundance_items_per_kg=("Particle_Abundance_items_per_kg", "sum"),
        Morphology_Corrected_Mass_Concentration_mg_per_kg=(
            "Recalculated_Total_mg_per_kg",
            "sum",
        ),
    )

    expected_conditions = condition_reference[
        [
            "Study_ID",
            "Condition_ID",
            "Morphology_Corrected_Mass_Concentration_mg_per_kg",
        ]
    ]
    condition_check = conditions.merge(
        expected_conditions,
        on=["Study_ID", "Condition_ID"],
        suffixes=("_recalculated", "_DataS3"),
        validate="one_to_one",
    )
    if len(condition_check) != 41:
        raise ValueError(
            f"Condition matching returned {len(condition_check)} rows; expected 41."
        )
    if not np.allclose(
        condition_check[
            "Morphology_Corrected_Mass_Concentration_mg_per_kg_recalculated"
        ],
        condition_check[
            "Morphology_Corrected_Mass_Concentration_mg_per_kg_DataS3"
        ],
        rtol=1e-8,
        atol=1e-10,
    ):
        raise ValueError("Recalculated condition-level values do not match Data S3.")

    # Calculate one median per study, then equal-weight the 13 study medians.
    study_medians = (
        conditions.groupby("Study_ID")[
            "Morphology_Corrected_Mass_Concentration_mg_per_kg"
        ]
        .median()
        .reset_index(name="Study_Median_mg_per_kg")
        .sort_values("Study_ID")
    )
    expected_studies = study_reference[
        ["Study_ID", "Study_Median_Mass_Concentration_mg_per_kg"]
    ]
    study_check = study_medians.merge(
        expected_studies, on="Study_ID", validate="one_to_one"
    )
    if len(study_check) != 13 or not np.allclose(
        study_check["Study_Median_mg_per_kg"],
        study_check["Study_Median_Mass_Concentration_mg_per_kg"],
        rtol=1e-8,
        atol=1e-10,
    ):
        raise ValueError("Recalculated study medians do not match Data S3.")

    # Match the percentile definition stored in Data S3.
    percentile_values = np.percentile(
        study_medians["Study_Median_mg_per_kg"].to_numpy(),
        [10, 50, 90],
        method="linear",
    )
    results = pd.DataFrame(
        {
            "Statistic": ["P10", "P50", "P90"],
            "Value_mg_per_kg_dry_soil": percentile_values,
        }
    )
    expected_statistics = statistics_reference.set_index("Statistic")["Value"].to_dict()
    for statistic, value in zip(["P10", "P50", "P90"], percentile_values):
        if statistic not in expected_statistics:
            raise ValueError(f"Data S3 is missing the {statistic} reference statistic.")
        if abs(float(value) - float(expected_statistics[statistic])) > 1e-8:
            raise ValueError(f"{statistic} does not match Data S3.")

    # Save transparent intermediate outputs for independent checking.
    recalculated.to_csv(
        out / "Fig3b_Particle_Bin_Recalculated.csv", index=False, encoding="utf-8-sig"
    )
    conditions.to_csv(
        out / "Fig3b_Condition_Level_Estimates.csv", index=False, encoding="utf-8-sig"
    )
    study_medians.to_csv(
        out / "Fig3b_Study_Level_Medians.csv", index=False, encoding="utf-8-sig"
    )
    results.to_csv(
        out / "Fig3b_Field_Reference_Statistics.csv", index=False, encoding="utf-8-sig"
    )

    print(results.to_string(index=False))
    print(
        f"Validated {len(recalculated)} particle-size bins, "
        f"{len(conditions)} sampling conditions, and "
        f"{len(study_medians)} independent studies."
    )
    print(f"Results saved to: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
