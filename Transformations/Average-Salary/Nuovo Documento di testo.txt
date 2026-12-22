import glob
import os
import openpyxl

cartella = "C:\\Uni\DV\Affordability-of-cars-in-Italy\Raw-data\Gross annual salary\\2008-2024"  # oppure inserisci il percorso, es. r"C:\Dati\IRPEF"
file_output = "unito.xlsx"

# Trova tutti gli .xlsx ordinati per nome (es. 2019.xlsx, 2020.xlsx, ...)
files = sorted(
    f for f in glob.glob(os.path.join(cartella, "*.xlsx"))
    if os.path.basename(f) != file_output and not os.path.basename(f).startswith("~$")
)

wb_out = openpyxl.Workbook()
ws_out = wb_out.active
ws_out.title = "Dati_Uniti"

riga_dest = 1

for i, path in enumerate(files):
    wb_in = openpyxl.load_workbook(path, data_only=True)
    ws_in = wb_in.worksheets[0]  # prende sempre il primo foglio

    # Primo file: dalla riga 11 in poi; successivi: dalla riga 13 in poi
    riga_inizio = 11 if i == 0 else 13
    # Per escludere la riga vuota (36) e la nota finale (37), sostituisci ws_in.max_row con 35
    riga_fine = ws_in.max_row

    # Copia le celle unite delle righe 11-12 solo per il primo file
    if i == 0:
        for merged in ws_in.merged_cells.ranges:
            if merged.min_row >= riga_inizio and merged.max_row <= 12:
                ws_out.merge_cells(
                    start_row=merged.min_row - riga_inizio + 1,
                    start_column=merged.min_col,
                    end_row=merged.max_row - riga_inizio + 1,
                    end_column=merged.max_col,
                )

    for r in range(riga_inizio, riga_fine + 1):
        for c in range(1, ws_in.max_column + 1):
            ws_out.cell(row=riga_dest, column=c, value=ws_in.cell(r, c).value)
        riga_dest += 1

    wb_in.close()

wb_out.save(file_output)
print(f"Fatto! Uniti {len(files)} file in '{file_output}'.")