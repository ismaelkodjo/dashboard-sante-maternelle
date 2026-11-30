"""
lo_recalc.py — Recalcul du classeur avec LibreOffice (API UNO) et contrôle des erreurs.

À exécuter avec le Python embarqué de LibreOffice (qui contient le module `uno`) :
    "C:/Program Files/LibreOffice/program/python.exe" scripts/lo_recalc.py <xlsx> <sortie.json> [capture.png]

Pour chaque scénario de filtres (Tous / un district / une année / une tranche d'âge),
le script écrit les filtres dans Parametres!C4:C6, lance calculateAll(), parcourt
toutes les cellules à formule des feuilles hors Donnees à la recherche d'une erreur
(#DIV/0!, #N/A, #NAME?, #REF!, #VALUE!…) et relève la valeur des indicateurs.
Le résultat est écrit en JSON ; il est ensuite comparé à pandas par 03_verification.py.
Le fichier source n'est jamais modifié (ouverture en lecture seule).
"""
import json
import os
import subprocess
import sys
import time

import uno
from com.sun.star.beans import PropertyValue
FORMULA_FLAG = 16  # com.sun.star.sheet.CellFlags.FORMULA

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
SCENARIOS = [
    ("Tous", "Tous", "Tous"),
    ("Dabaro", "Tous", "Tous"),
    ("Tous", "2025", "Tous"),
    ("Mokéla", "2024", "<18 ans"),
]


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def connect():
    proc = subprocess.Popen([SOFFICE, "--headless", "--invisible", "--norestore", "--nologo",
                             '--accept=socket,host=127.0.0.1,port=2002;urp;'])
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            ctx = resolver.resolve("uno:socket,host=127.0.0.1,port=2002;urp;StarOffice.ComponentContext")
            return proc, ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        except Exception:
            time.sleep(1)
    raise RuntimeError("LibreOffice ne répond pas")


def scan(doc):
    """Parcourt uniquement les cellules à formule (queryContentCells) hors Donnees."""
    erreurs, n_formules = [], 0
    for i in range(doc.Sheets.Count):
        sh = doc.Sheets.getByIndex(i)
        if sh.Name == "Donnees":
            continue
        cells = sh.queryContentCells(FORMULA_FLAG).Cells.createEnumeration()
        while cells.hasMoreElements():
            cell = cells.nextElement()
            n_formules += 1
            if cell.getError() != 0:
                erreurs.append(f"{sh.Name}!{cell.AbsoluteName.split('.')[-1]} err={cell.getError()} {cell.Formula}")
    return n_formules, erreurs


def main():
    src, out = os.path.abspath(sys.argv[1]), sys.argv[2]
    png = sys.argv[3] if len(sys.argv) > 3 else None
    proc, desktop = connect()
    try:
        doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0,
                                           (prop("Hidden", True), prop("ReadOnly", True)))
        p = doc.Sheets.getByName("Parametres")
        calc = doc.Sheets.getByName("Calculs")
        res = []
        for dist, an, age in SCENARIOS:
            p.getCellRangeByName("C4").String = dist
            p.getCellRangeByName("C5").String = an
            p.getCellRangeByName("C6").String = age
            doc.calculateAll()
            n_f, errs = scan(doc)
            kpi = {calc.getCellByPosition(2, r).String: calc.getCellByPosition(5, r).Value for r in range(13, 24)}
            extra = {"N": calc.getCellRangeByName("C7").Value, "cpn_moyen": calc.getCellRangeByName("C10").Value}
            # sections 5 (lieu x nb CPN) et 6 (distance) : recherche par libellé
            tables = {}
            for r in range(24, 120):
                lab = calc.getCellByPosition(1, r).String
                if lab:
                    tables[lab] = [calc.getCellByPosition(c, r).Value for c in range(2, 8)]
            res.append({"filtres": [dist, an, age], "formules": n_f, "erreurs": errs,
                        "kpi": kpi, "extra": extra, "tables": tables,
                        "bandeau": doc.Sheets.getByName("Dashboard").getCellRangeByName("B2").String})
            print(f"{dist}/{an}/{age} : {n_f} formules, {len(errs)} erreur(s)")
        if png:  # capture du Dashboard (filtres « Tous »)
            for a, v in zip(("C4", "C5", "C6"), ("Tous", "Tous", "Tous")):
                p.getCellRangeByName(a).String = v
            doc.calculateAll()
            ctrl = doc.CurrentController
            ctrl.setActiveSheet(doc.Sheets.getByName("Dashboard"))
            doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(png)),
                           (prop("FilterName", "calc_png_Export"),
                            prop("FilterData", uno.Any("[]com.sun.star.beans.PropertyValue", tuple([
                                prop("PixelWidth", 1800), prop("PixelHeight", 1300)]))),))
            pdf = os.path.splitext(png)[0] + ".pdf"
            doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(pdf)),
                           (prop("FilterName", "calc_pdf_Export"),))
        doc.close(True)
        with open(out, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=1)
    finally:
        try:
            desktop.terminate()
        except Exception:
            pass
        time.sleep(2)
        proc.kill()


if __name__ == "__main__":
    main()
