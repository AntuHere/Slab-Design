"""
Generate a slab-design workbook from a reusable Excel template.

This script keeps the moment-coefficient graph data inside the code, then
updates an Antu-Slab style workbook from a layout specification.

Image-only extraction needs an OCR engine. If pytesseract is installed, this
script can be extended to read dimension text from the image. The reliable path
today is to pass the bay dimensions/spec as JSON.

Example:
    python generate_slab_excel.py --layout-spec layout_example.json
"""

from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


DEFAULT_TEMPLATE = Path("outputs/slab_design_sec_b/Antu-Slab.xlsx")
DEFAULT_OUTPUT = Path("outputs/slab_design_sec_b/generated-slab-design.xlsx")


SPAN_RATIOS = [0.50, 0.55, 0.60, 0.65, 0.70, 0.75, 0.80, 0.85, 0.90, 0.95, 1.00]

# Columns: Ca(D)+, Ca(L)+, Ca-, Cb(D)+, Cb(L)+, Cb-
COEFF_LOOKUP: dict[int, list[list[float]]] = {
    1: [
        [0.000, 0.095, 0.000, 0.006, 0.006, 0.000],
        [0.000, 0.088, 0.000, 0.008, 0.008, 0.000],
        [0.000, 0.081, 0.000, 0.010, 0.010, 0.000],
        [0.000, 0.074, 0.000, 0.013, 0.013, 0.000],
        [0.000, 0.068, 0.000, 0.016, 0.016, 0.000],
        [0.000, 0.061, 0.000, 0.020, 0.020, 0.000],
        [0.000, 0.056, 0.000, 0.023, 0.023, 0.000],
        [0.000, 0.050, 0.000, 0.026, 0.026, 0.000],
        [0.000, 0.045, 0.000, 0.029, 0.029, 0.000],
        [0.000, 0.040, 0.000, 0.034, 0.034, 0.000],
        [0.000, 0.037, 0.000, 0.037, 0.037, 0.000],
    ],
    2: [
        [0.037, 0.066, 0.086, 0.002, 0.004, 0.006],
        [0.035, 0.062, 0.084, 0.003, 0.006, 0.007],
        [0.034, 0.058, 0.081, 0.004, 0.009, 0.010],
        [0.032, 0.053, 0.077, 0.006, 0.011, 0.014],
        [0.030, 0.049, 0.074, 0.007, 0.014, 0.017],
        [0.028, 0.045, 0.069, 0.009, 0.016, 0.022],
        [0.026, 0.041, 0.065, 0.011, 0.018, 0.027],
        [0.024, 0.037, 0.060, 0.012, 0.020, 0.032],
        [0.022, 0.034, 0.055, 0.014, 0.022, 0.037],
        [0.020, 0.030, 0.050, 0.016, 0.025, 0.041],
        [0.018, 0.027, 0.045, 0.018, 0.028, 0.045],
    ],
    3: [
        [0.080, 0.088, 0.000, 0.007, 0.007, 0.022],
        [0.071, 0.080, 0.000, 0.009, 0.009, 0.028],
        [0.062, 0.071, 0.000, 0.011, 0.011, 0.036],
        [0.054, 0.064, 0.000, 0.014, 0.014, 0.044],
        [0.046, 0.057, 0.000, 0.016, 0.016, 0.050],
        [0.040, 0.051, 0.000, 0.018, 0.018, 0.057],
        [0.034, 0.045, 0.000, 0.020, 0.021, 0.061],
        [0.029, 0.040, 0.000, 0.022, 0.023, 0.065],
        [0.025, 0.035, 0.000, 0.024, 0.025, 0.070],
        [0.021, 0.031, 0.000, 0.026, 0.029, 0.072],
        [0.018, 0.027, 0.000, 0.028, 0.032, 0.077],
    ],
    4: [
        [0.059, 0.077, 0.094, 0.004, 0.005, 0.007],
        [0.056, 0.072, 0.092, 0.006, 0.007, 0.009],
        [0.053, 0.067, 0.089, 0.008, 0.010, 0.012],
        [0.050, 0.062, 0.085, 0.010, 0.012, 0.015],
        [0.046, 0.057, 0.081, 0.012, 0.014, 0.020],
        [0.043, 0.052, 0.076, 0.014, 0.016, 0.024],
        [0.039, 0.048, 0.071, 0.017, 0.020, 0.029],
        [0.036, 0.043, 0.066, 0.020, 0.024, 0.034],
        [0.033, 0.039, 0.060, 0.023, 0.027, 0.040],
        [0.030, 0.035, 0.055, 0.025, 0.029, 0.045],
        [0.027, 0.032, 0.050, 0.028, 0.030, 0.050],
    ],
    5: [
        [0.039, 0.068, 0.090, 0.002, 0.004, 0.000],
        [0.038, 0.063, 0.089, 0.003, 0.006, 0.000],
        [0.037, 0.059, 0.088, 0.004, 0.008, 0.000],
        [0.036, 0.055, 0.087, 0.005, 0.010, 0.000],
        [0.035, 0.051, 0.086, 0.006, 0.012, 0.000],
        [0.033, 0.047, 0.085, 0.008, 0.014, 0.000],
        [0.032, 0.044, 0.083, 0.010, 0.017, 0.000],
        [0.031, 0.041, 0.082, 0.012, 0.020, 0.000],
        [0.029, 0.037, 0.080, 0.014, 0.022, 0.000],
        [0.028, 0.034, 0.079, 0.016, 0.024, 0.000],
        [0.027, 0.032, 0.075, 0.018, 0.027, 0.000],
    ],
    6: [
        [0.061, 0.078, 0.097, 0.003, 0.004, 0.000],
        [0.058, 0.073, 0.096, 0.004, 0.005, 0.000],
        [0.056, 0.068, 0.095, 0.006, 0.007, 0.000],
        [0.054, 0.064, 0.093, 0.007, 0.008, 0.000],
        [0.051, 0.060, 0.091, 0.009, 0.011, 0.000],
        [0.048, 0.055, 0.088, 0.012, 0.014, 0.000],
        [0.045, 0.051, 0.086, 0.015, 0.017, 0.000],
        [0.042, 0.046, 0.083, 0.017, 0.020, 0.000],
        [0.039, 0.042, 0.079, 0.021, 0.024, 0.000],
        [0.036, 0.038, 0.075, 0.024, 0.027, 0.000],
        [0.033, 0.035, 0.071, 0.027, 0.032, 0.000],
    ],
    7: [
        [0.089, 0.092, 0.000, 0.007, 0.007, 0.014],
        [0.081, 0.085, 0.000, 0.009, 0.009, 0.019],
        [0.073, 0.078, 0.000, 0.012, 0.012, 0.024],
        [0.065, 0.070, 0.000, 0.014, 0.014, 0.032],
        [0.058, 0.063, 0.000, 0.017, 0.017, 0.039],
        [0.051, 0.056, 0.000, 0.020, 0.020, 0.045],
        [0.045, 0.051, 0.000, 0.023, 0.022, 0.051],
        [0.040, 0.045, 0.000, 0.026, 0.025, 0.058],
        [0.035, 0.040, 0.000, 0.029, 0.028, 0.063],
        [0.031, 0.036, 0.000, 0.032, 0.032, 0.068],
        [0.027, 0.032, 0.000, 0.034, 0.035, 0.072],
    ],
    8: [
        [0.056, 0.076, 0.089, 0.004, 0.005, 0.010],
        [0.052, 0.070, 0.085, 0.005, 0.006, 0.014],
        [0.048, 0.065, 0.080, 0.007, 0.008, 0.019],
        [0.044, 0.059, 0.074, 0.009, 0.010, 0.025],
        [0.040, 0.054, 0.068, 0.011, 0.013, 0.029],
        [0.036, 0.049, 0.061, 0.013, 0.015, 0.036],
        [0.032, 0.044, 0.055, 0.015, 0.017, 0.042],
        [0.029, 0.040, 0.049, 0.017, 0.019, 0.047],
        [0.025, 0.035, 0.043, 0.019, 0.021, 0.052],
        [0.022, 0.031, 0.038, 0.021, 0.023, 0.056],
        [0.020, 0.028, 0.033, 0.023, 0.030, 0.061],
    ],
    9: [
        [0.038, 0.067, 0.088, 0.002, 0.004, 0.003],
        [0.037, 0.063, 0.086, 0.003, 0.005, 0.005],
        [0.036, 0.059, 0.085, 0.004, 0.006, 0.006],
        [0.034, 0.054, 0.083, 0.005, 0.008, 0.008],
        [0.033, 0.050, 0.081, 0.006, 0.011, 0.011],
        [0.031, 0.046, 0.078, 0.007, 0.014, 0.014],
        [0.029, 0.042, 0.075, 0.010, 0.018, 0.017],
        [0.028, 0.039, 0.072, 0.013, 0.021, 0.021],
        [0.026, 0.036, 0.068, 0.015, 0.023, 0.025],
        [0.024, 0.032, 0.065, 0.017, 0.025, 0.029],
        [0.022, 0.030, 0.061, 0.021, 0.026, 0.033],
    ],
}


@dataclass
class TwoWaySlab:
    slab: int
    width: float
    height: float
    case: int

    @property
    def clear_short(self) -> float:
        return min(self.width, self.height) - 1

    @property
    def clear_long(self) -> float:
        return max(self.width, self.height) - 1

    @property
    def dimension_label(self) -> str:
        return f"{self.width:g}' * {self.height:g}'"


@dataclass
class OneWaySlab:
    slab: int
    clear_span: float
    thickness: float
    dimension_label: str


def interpolate(xs: list[float], ys: list[float], x: float) -> float:
    if x <= xs[0]:
        return ys[0]
    if x >= xs[-1]:
        return ys[-1]
    for i in range(len(xs) - 1):
        if xs[i] <= x <= xs[i + 1]:
            return ys[i] + (x - xs[i]) * (ys[i + 1] - ys[i]) / (xs[i + 1] - xs[i])
    raise ValueError(f"span ratio is outside graph range: {x}")


def coefficients(case: int, span_ratio: float) -> list[float]:
    if case not in COEFF_LOOKUP:
        raise ValueError(f"case must be 1-9, got {case}")
    series_by_coeff = list(zip(*COEFF_LOOKUP[case]))
    return [round(interpolate(SPAN_RATIOS, list(series), span_ratio) + 1e-12, 3) for series in series_by_coeff]


def default_spec_from_bays(horizontal_bays: list[float], vertical_bays: list[float]) -> dict[str, Any]:
    if len(horizontal_bays) < 3 or len(vertical_bays) < 3:
        raise ValueError("Need at least 3 horizontal bays and 3 vertical bays.")
    w1, w2, w3 = horizontal_bays[:3]
    h1, h2, h3 = vertical_bays[:3]
    usable_width = sum(horizontal_bays[:3])
    return {
        "two_way": [
            {"slab": 1, "width": w1, "height": h1, "case": 4},
            {"slab": 2, "width": w2, "height": h1, "case": 5},
            {"slab": 3, "width": w3, "height": h1, "case": 9},
            {"slab": 4, "width": w1, "height": h2, "case": 5},
            {"slab": 5, "width": w3, "height": h2, "case": 9},
            {"slab": 6, "width": w1, "height": h3, "case": 4},
            {"slab": 7, "width": w2, "height": h3, "case": 9},
            {"slab": 8, "width": w3, "height": h3, "case": 9},
        ],
        "one_way": [
            {"slab": 10, "clear_span": 3.5, "thickness": 4.2, "dimension_label": f"4' * {usable_width:g}'"},
            {"slab": 9, "clear_span": 6.5, "thickness": 7.8, "dimension_label": "7' * 18'"},
        ],
    }


def load_spec(path: Path | None, horizontal_bays: str | None, vertical_bays: str | None) -> dict[str, Any]:
    if path:
        return json.loads(path.read_text(encoding="utf-8"))
    if horizontal_bays and vertical_bays:
        h = [float(x.strip()) for x in horizontal_bays.split(",") if x.strip()]
        v = [float(x.strip()) for x in vertical_bays.split(",") if x.strip()]
        return default_spec_from_bays(h, v)
    raise SystemExit("Provide --layout-spec or both --horizontal-bays and --vertical-bays.")


def parse_image_layout(_image_path: Path) -> dict[str, Any]:
    raise SystemExit(
        "Image-only parsing needs OCR. Install/configure pytesseract or pass dimensions with "
        "--horizontal-bays and --vertical-bays. The coefficient graph is already built in."
    )


def write_workbook(template: Path, output: Path, spec: dict[str, Any]) -> None:
    wb = load_workbook(template)
    ws = wb["2 Way"]
    one = wb["1 Way"]

    two_way = [TwoWaySlab(**item) for item in spec["two_way"]]
    if len(two_way) > 8:
        raise ValueError("Antu-Slab template currently has 8 two-way slab rows.")

    for i, slab in enumerate(two_way):
        row = 5 + i
        moment_row = 17 + i
        spacing_row = 28 + i
        short_span = slab.clear_short
        long_span = slab.clear_long
        span_ratio = short_span / long_span

        ws.cell(row, 3).value = slab.slab
        ws.cell(row, 4).value = short_span
        ws.cell(row, 5).value = long_span
        ws.cell(row, 6).value = f"=D{row}/E{row}"
        ws.cell(row, 7).value = slab.case
        for col, value in enumerate(coefficients(slab.case, span_ratio), start=8):
            ws.cell(row, col).value = value
            ws.cell(row, col).number_format = "0.000"
        ws.cell(row, 18).value = slab.dimension_label

        ws.cell(moment_row, 3).value = slab.slab
        ws.cell(spacing_row, 3).value = slab.slab
        ws.cell(spacing_row, 11).value = slab.slab

    for item, row in zip([OneWaySlab(**x) for x in spec.get("one_way", [])], [13, 14]):
        one.cell(row, 2).value = item.slab
        one.cell(row, 3).value = item.clear_span
        one.cell(row, 4).value = item.thickness
        one.cell(row, 5).value = f"=1.4*((D{row}/12)*150/1000+35/1000+25/1000)+1.7*0.05"
        one.cell(row, 6).value = f"=E{row}*C{row}*C{row}/2"
        one.cell(row, 7).value = f"=0.51*(1-SQRT(1-F{row}/(1.1475*(D{row}-1)*(D{row}-1))))*(D{row}-1)"
        one.cell(row, 8).value = f"=0.0018*12*D{row}"
        one.cell(row, 9).value = f"=12*0.11/G{row}"
        one.cell(row, 10).value = f"=1+SQRT((F{row}*12)/(0.9*0.01604*12*60*(1-0.59*0.01604*20)))"
        one.cell(row, 11).value = "Ok"
        one.cell(row, 12).value = item.dimension_label
        one.cell(row, 13).value = f"=5*D{row}"

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--layout-spec", type=Path)
    parser.add_argument("--horizontal-bays", help="Comma-separated top bay dimensions, e.g. 18,18,14,4")
    parser.add_argument("--vertical-bays", help="Comma-separated side bay dimensions, e.g. 18,20,15,7")
    parser.add_argument("--image", type=Path, help="Reserved for OCR-based image extraction.")
    args = parser.parse_args()

    if args.image:
        spec = parse_image_layout(args.image)
    else:
        spec = load_spec(args.layout_spec, args.horizontal_bays, args.vertical_bays)
    write_workbook(args.template, args.output, spec)
    print(output_message(args.output))


def output_message(output: Path) -> str:
    return f"Generated workbook: {output.resolve()}"


if __name__ == "__main__":
    main()
