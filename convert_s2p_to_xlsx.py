from __future__ import annotations

import argparse
import math
import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook


def parse_option_line(line: str) -> tuple[str, str]:
    tokens = line.split()
    if not tokens or tokens[0] != "#":
        raise ValueError("Некорректная строка опций Touchstone.")

    frequency_unit = tokens[1].upper()
    data_format = tokens[3].upper()
    return frequency_unit, data_format


def frequency_to_ghz(value: float, unit: str) -> float:
    multipliers = {
        "HZ": 1e-9,
        "KHZ": 1e-6,
        "MHZ": 1e-3,
        "GHZ": 1.0,
    }

    try:
        return value * multipliers[unit]
    except KeyError as error:
        raise ValueError(f"Неподдерживаемая единица частоты: {unit}") from error


def complex_to_db(real: float, imag: float) -> float:
    magnitude = math.hypot(real, imag)
    if magnitude == 0:
        return float("-inf")
    return 20 * math.log10(magnitude)


def parse_s2p_file(file_path: Path) -> list[tuple[float, float, float]]:
    frequency_unit: str | None = None
    data_format: str | None = None
    rows: list[tuple[float, float, float]] = []

    with file_path.open("r", encoding="utf-8") as source:
        for raw_line in source:
            line = raw_line.strip()
            if not line or line.startswith("!"):
                continue

            if line.startswith("#"):
                frequency_unit, data_format = parse_option_line(line)
                continue

            if frequency_unit is None or data_format is None:
                raise ValueError(f"В файле {file_path.name} отсутствует строка опций Touchstone.")

            if data_format != "RI":
                raise ValueError(
                    f"Файл {file_path.name} использует формат {data_format}, поддерживается только RI."
                )

            parts = line.split()
            if len(parts) < 5:
                continue

            values = [float(part) for part in parts]
            frequency_ghz = frequency_to_ghz(values[0], frequency_unit)
            s11_db = complex_to_db(values[1], values[2])
            s21_db = complex_to_db(values[3], values[4])
            rows.append((frequency_ghz, s11_db, s21_db))

    return rows


def write_xlsx(file_path: Path, rows: list[tuple[float, float, float]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "S-parameters"
    sheet.append(["Частота, ГГц", "S11, дБ", "S21, дБ"])

    for row in rows:
        sheet.append(list(row))

    for column in ("A", "B", "C"):
        for cell in sheet[column][1:]:
            cell.number_format = "0.000000"

    workbook.save(file_path)


def write_png(file_path: Path, rows: list[tuple[float, float, float]]) -> None:
    frequencies = [row[0] for row in rows]
    s11 = [row[1] for row in rows]
    s21 = [row[2] for row in rows]

    fig, ax = plt.subplots(figsize=(10, 6))
    ax.plot(frequencies, s11, label="S11, дБ")
    ax.plot(frequencies, s21, label="S21, дБ")
    ax.set_xlabel("Частота, ГГц")
    ax.set_ylabel("Уровень, дБ")
    ax.set_title(file_path.stem)
    ax.legend()
    ax.grid(True)
    fig.tight_layout()
    fig.savefig(file_path, dpi=1200)
    plt.close(fig)


def convert_all_s2p(directory: Path, plot: bool = False) -> int:
    converted_count = 0

    for s2p_file in sorted(directory.glob("*.s2p")):
        rows = parse_s2p_file(s2p_file)
        output_file = s2p_file.with_suffix(".xlsx")
        write_xlsx(output_file, rows)
        converted_count += 1
        print(f"Преобразован: {s2p_file.name} -> {output_file.name}")
        if plot:
            png_file = s2p_file.with_suffix(".png")
            write_png(png_file, rows)
            print(f"График:       {s2p_file.name} -> {png_file.name}")

    return converted_count


def wait_before_exit() -> None:
    if sys.stdin is None:
        return

    try:
        if sys.stdin.isatty():
            input("Нажмите Enter для выхода...")
    except (EOFError, OSError):
        return


def main() -> None:
    parser = argparse.ArgumentParser(description="Конвертация .s2p в .xlsx")
    parser.add_argument("--plot", action="store_true", help="Сохранять графики PNG 1200 DPI")
    args = parser.parse_args()

    directory = Path.cwd()
    converted_count = convert_all_s2p(directory, plot=args.plot)

    if converted_count == 0:
        print("Файлы .s2p не найдены.")
        return

    print(f"Готово. Обработано файлов: {converted_count}")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"Ошибка: {error}")
    finally:
        wait_before_exit()