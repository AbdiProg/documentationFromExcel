from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.utils import get_column_letter
import qrcode
import os

wb = load_workbook("C:/Users/H02D/OneDrive - Mainova AG/Dokumente/Film-Dokumentation_2.xlsx")
ws = wb.active
"""
qr = qrcode.QRCode(
    version=None,     # automatisch
    box_size=4,       # Größe einstellen
    border=2          # etwas weniger Rand
)
"""

for col in range(2, ws.max_column + 1):

    strForQRCode =  ""

    for row in range(2, ws.max_row):
            wert = ws.cell(row=row, column=col).value
            title = ws.cell(row=row, column=1).value
            strForQRCode = strForQRCode+title+" = "+str(wert)+"\n"


    #qr.add_data(strForQRCode)

    img = qrcode.make(strForQRCode)
    img = img.resize((150, 150))

    img.save(f"C:/Users/H02D/Documents/qr_spalte_{col}.png")


"""

for row in range(2, ws.max_row + 1):

    daten = {
        "komponentenname": ws[f"B{row}"].value,
        "komponenten-nr.": ws[f"B{row}"].value,
        "inhaber": ws[f"B{row}"].value,
        "tagDerErstellung": ws[f"B{row}"].value,
        "beschreibung":
    }

    text = ";".join(
        f"{k}={v}"
        for k, v in daten.items()
        if v is not None
    )

    dateiname = f"qr/qr_{row}.png"

    qr = qrcode.make(text)
    qr.save(dateiname)

    bild = Image(dateiname)
    bild.width = 80
    bild.height = 80

    ws.add_image(bild, f"F{row}")

"""