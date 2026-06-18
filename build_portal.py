#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador del portal BEX COMUNICA - Seguro Coboser.
Lee el Excel de beneficiarios y el PDF del catalogo, y produce un unico
archivo index.html autocontenido (CSS + JS embebidos, PDF en base64).
"""
import base64
import json
import re
import openpyxl

XLSX = "SEGURO COBOSER JUNIO 2026 (1).xlsx"
PDF = "CATALOGO APPBENEFICIOS BASICO.pdf"
OUT = "index.html"


def clean(s):
    if s is None:
        return ""
    return re.sub(r"\s+", " ", str(s)).strip()


def load_beneficiarios():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    registros = []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for row in rows[1:]:  # saltar encabezado
            if not row or row[1] is None:
                continue
            nombres = clean(row[1])
            apellidos = clean(row[2])
            ciudad = clean(row[4]).upper()
            genero = clean(row[6]).upper()
            estado = clean(row[7]).upper()
            nombre_completo = clean(f"{nombres} {apellidos}").title()
            # Normalizar genero a etiqueta corta
            g = "Femenino" if genero.startswith("F") else "Masculino" if genero.startswith("M") else genero.title()
            if not nombre_completo:
                continue
            registros.append({
                "nombre": nombre_completo,
                "ciudad": ciudad.title(),
                "ciudadKey": ciudad,
                "genero": g,
                "estado": estado.title() if estado else "Vigente",
            })
    return registros


def encode_pdf():
    with open(PDF, "rb") as f:
        return base64.b64encode(f.read()).decode("ascii")


def main():
    beneficiarios = load_beneficiarios()
    pdf_b64 = encode_pdf()
    data_json = json.dumps(beneficiarios, ensure_ascii=False)

    # Conteo por ciudad para chips
    from collections import Counter
    counts = Counter(b["ciudadKey"] for b in beneficiarios)
    total = len(beneficiarios)

    with open("template.html", "r", encoding="utf-8") as t:
        html = t.read()

    html = html.replace("/*__DATA__*/", data_json)
    html = html.replace("__PDF_B64__", pdf_b64)
    html = html.replace("__TOTAL__", str(total))

    with open(OUT, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"OK -> {OUT}")
    print(f"Beneficiarios: {total}")
    print("Por ciudad:", dict(counts))


if __name__ == "__main__":
    main()
