from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from copy import copy
import os

TEMPLATE_FILE = "6_мактаб_битирувчилар_бандлиги_бўйича_.xlsx"
FILE_48 = "11-SINF HAQIDA MALUMOT TO'LIQ2.xlsx"
FILE_8 = "Farg'ona_viloyati_11_синф_битирувчилари_8_m.xlsx"

OUTPUT_48 = "48-maktab.xlsx"
OUTPUT_8 = "8-maktab.xlsx"


def copy_sheet(source_sheet, target_sheet):
    for row in source_sheet.iter_rows():
        for cell in row:
            new = target_sheet[cell.coordinate]
            new.value = cell.value

            if cell.has_style:
                new.font = copy(cell.font)
                new.fill = copy(cell.fill)
                new.border = copy(cell.border)
                new.alignment = copy(cell.alignment)
                new.number_format = copy(cell.number_format)
                new.protection = copy(cell.protection)

    for col, dim in source_sheet.column_dimensions.items():
        target_sheet.column_dimensions[col].width = dim.width

    for row, dim in source_sheet.row_dimensions.items():
        target_sheet.row_dimensions[row].height = dim.height

    for rng in source_sheet.merged_cells.ranges:
        target_sheet.merge_cells(str(rng))


def create_template():
    wb = load_workbook(TEMPLATE_FILE)

    ws = wb[wb.sheetnames[1]]

    last = ws.max_row

    if last > 7:
        ws.delete_rows(8, last)

    return wb, ws


def save_book(book, filename):
    book.save(filename)
    print(filename, "tayyor")


def write_header(ws, school):

    ws["A1"] = f"{school} BITIRUVCHILARI"

    ws["A1"].font = Font(
        bold=True,
        size=16
    )

    ws["A1"].alignment = Alignment(
        horizontal="center"
    )


def append_student(
    ws,
    number,
    fullname,
    pinfl,
    phone
):

    row = ws.max_row + 1

    ws.cell(row,1).value = number
    ws.cell(row,2).value = fullname
    ws.cell(row,3).value = pinfl
    ws.cell(row,4).value = phone

    thin = Side(style="thin")

    for c in range(1,5):
        ws.cell(row,c).border = Border(
            left=thin,
            right=thin,
            top=thin,
            bottom=thin
        )

