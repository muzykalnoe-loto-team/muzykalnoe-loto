import json

from openpyxl import Workbook

from scripts.song_names import split_raw

SEND_LIST_NAME = "Список песен на отправку.xlsx"


def export_send_list(selected: list[str], output_path: str) -> None:
    if len(selected) != 90:
        raise ValueError("В списке на отправку должно быть ровно 90 песен")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Песни"
    for row, song in enumerate(selected, start=1):
        artist, title = split_raw(song)
        cell = sheet.cell(row, 1, f"{artist} - {title}")
        cell.data_type = "s"
    sheet.column_dimensions["A"].width = min(90, max(len(cell.value) for cell in sheet["A"]) + 4)
    workbook.save(output_path)


def export_selection(selected: list[str], output_path: str, kinds: list[str] | None = None) -> None:
    barrels = [{"number": i + 1, "song": song} for i, song in enumerate(selected)]
    if kinds is not None:
        if len(kinds) != len(selected):
            raise ValueError("Видов слайдов должно быть столько же, сколько песен")
        for barrel, kind in zip(barrels, kinds):
            barrel["kind"] = kind
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump({"barrels": barrels}, f, ensure_ascii=False, indent=2)
