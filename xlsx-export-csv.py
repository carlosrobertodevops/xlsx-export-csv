#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import csv
import os
from pathlib import Path
from typing import List, Tuple
import zipfile

import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor


def xlsx_to_csvs(
    xlsx_path: Path, out_dir: Path, delimiter: str = ",", encoding: str = "utf-8-sig"
):
    out_dir.mkdir(parents=True, exist_ok=True)
    # Lê todas as sheets como dict {sheet_name: DataFrame}
    sheets = pd.read_excel(xlsx_path, sheet_name=None, dtype=str, engine="openpyxl")
    for sheet_name, df in sheets.items():
        # Garante que None vire string vazia para não quebrar CSV
        df = df.fillna("")
        # Nome de arquivo seguro
        safe = (
            "".join(
                c if c.isalnum() or c in "-._ " else "_" for c in sheet_name
            ).strip()
            or "Sheet"
        )
        csv_path = out_dir / f"{safe}.csv"
        df.to_csv(csv_path, index=False, sep=delimiter, encoding=encoding)
        print(f"[OK] CSV gerado: {csv_path}")


def extract_media_images(xlsx_path: Path, images_dir: Path) -> List[Path]:
    """
    Extrai arquivos de xl/media/* do xlsx (zip).
    Retorna a lista de paths extraídos, ordenada alfabeticamente.
    """
    images_dir.mkdir(parents=True, exist_ok=True)
    out_files: List[Path] = []
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        members = [m for m in zf.namelist() if m.startswith("xl/media/")]
        members.sort()  # image1.png, image2.jpeg, ...
        for m in members:
            dest = images_dir / Path(m).name
            with zf.open(m) as src, open(dest, "wb") as dst:
                dst.write(src.read())
            out_files.append(dest)
            print(f"[OK] Imagem extraída: {dest.name}")
    return out_files


def _anchor_to_cell(anchor) -> Tuple[int, int]:
    """
    Converte âncora openpyxl em (row, col) 1-based aproximado.
    """
    if isinstance(anchor, OneCellAnchor):
        r = anchor._from.row + 1
        c = anchor._from.col + 1
        return r, c
    if isinstance(anchor, TwoCellAnchor):
        r = anchor._from.row + 1
        c = anchor._from.col + 1
        return r, c
    # Fallback desconhecido
    return 1, 1


def _col_to_letter(col_idx: int) -> str:
    """
    1 -> A, 2 -> B ...
    """
    s = ""
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def build_images_manifest(xlsx_path: Path, images_paths: List[Path], out_dir: Path):
    """
    Gera images_manifest.csv com (sheet, order_in_sheet, approx_cell, suggested_file).
    Pareia a posição das imagens (via openpyxl) com a lista de arquivos extraídos de xl/media
    usando ordem relativa.
    """
    wb = load_workbook(filename=xlsx_path, data_only=True)
    # Flatten lista ordenada (global) de arquivos de imagem
    media_sorted = sorted(images_paths, key=lambda p: p.name.lower())
    media_idx = 0

    manifest_rows = []
    for ws in wb.worksheets:
        # openpyxl expõe imagens em ws._images (lista)
        images = getattr(ws, "_images", [])
        for i, img in enumerate(images, start=1):
            row, col = _anchor_to_cell(img.anchor)
            cell = f"{_col_to_letter(col)}{row}"

            suggested = ""
            if media_idx < len(media_sorted):
                suggested = media_sorted[media_idx].name
                media_idx += 1

            manifest_rows.append(
                {
                    "sheet": ws.title,
                    "order_in_sheet": i,
                    "approx_cell": cell,
                    "suggested_media_file": suggested,
                }
            )

    # Salva CSV do manifesto
    manifest_path = out_dir / "images_manifest.csv"
    with open(manifest_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "sheet",
                "order_in_sheet",
                "approx_cell",
                "suggested_media_file",
            ],
        )
        writer.writeheader()
        writer.writerows(manifest_rows)

    print(f"[OK] Manifesto de imagens: {manifest_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Converte XLSX -> CSV(s) e extrai imagens embutidas."
    )
    parser.add_argument("xlsx", type=str, help="Caminho do arquivo .xlsx de entrada")
    parser.add_argument(
        "-o", "--out", type=str, default="out_xlsx_export", help="Diretório de saída"
    )
    parser.add_argument(
        "--delimiter", type=str, default=",", help="Delimitador CSV (padrão ,)"
    )
    parser.add_argument(
        "--encoding",
        type=str,
        default="utf-8-sig",
        help="Encoding do CSV (padrão utf-8-sig)",
    )
    args = parser.parse_args()

    xlsx_path = Path(args.xlsx).expanduser().resolve()
    out_dir = Path(args.out).expanduser().resolve()
    images_dir = out_dir / "images"

    if not xlsx_path.exists():
        raise SystemExit(f"Arquivo não encontrado: {xlsx_path}")

    print(f"[INFO] Entrada: {xlsx_path}")
    print(f"[INFO] Saída:   {out_dir}")

    # 1) CSVs por aba
    xlsx_to_csvs(xlsx_path, out_dir, delimiter=args.delimiter, encoding=args.encoding)

    # 2) Extrai imagens de xl/media
    imgs = extract_media_images(xlsx_path, images_dir)

    # 3) Manifesto de posição (~celular) das imagens por aba
    build_images_manifest(xlsx_path, imgs, out_dir)

    print("\n[FEITO] Conversão & extração concluídas.")


if __name__ == "__main__":
    main()
