"""Pruebas sin red del lector y de los archivos publicados."""
import csv
import unittest
from decimal import Decimal
from unittest.mock import patch

import openpyxl
from lxml import html
import scraper


class Catalogo(unittest.TestCase):
    def test_lector_de_producto(self):
        doc = html.fromstring("""
            <main><ul class="breadcrumb"><li>Inicio</li><li>Libros</li>
            <li><a>Poesía</a></li></ul>
            <div class="product_main"><h1>Ñandutí</h1>
            <p class="star-rating Three"></p></div>
            <table class="table-striped">
            <tr><th>Price (incl. tax)</th><td>£12.40</td></tr>
            <tr><th>Availability</th><td>In stock (7 available)</td></tr>
            <tr><th>UPC</th><td>00123</td></tr></table></main>
        """)
        url = "https://example.invalid/producto/"
        with patch.object(scraper, "bajar", return_value=doc):
            self.assertEqual(scraper.libro(url), {
                "Title": "Ñandutí", "Category": "Poesía", "Price (GBP)": 12.4,
                "Rating": 3, "Stock": 7, "UPC": "00123", "URL": url,
            })

    def test_las_dos_exportaciones_coinciden(self):
        ruta = scraper.CARPETA / "books_catalog_2026-10-16.csv"
        with ruta.open(encoding="utf-8-sig", newline="") as archivo:
            filas = list(csv.reader(archivo))
        self.assertEqual(len(filas), 1001)
        self.assertEqual(len({r[5] for r in filas[1:]}), 1000)
        self.assertEqual(len({r[6] for r in filas[1:]}), 1000)
        libro = openpyxl.load_workbook(ruta.with_suffix(".xlsx"), read_only=True)
        try:
            excel = libro["Books"].values
            self.assertEqual(tuple(filas[0]), next(excel))
            for i, (csv_row, xls_row) in enumerate(zip(filas[1:], excel, strict=True), 2):
                titulo, categoria, precio, puntos, stock, upc, url = csv_row
                self.assertEqual((titulo, categoria, Decimal(precio), int(puntos), int(stock), upc, url),
                                 (*xls_row[:2], Decimal(str(xls_row[2])), *xls_row[3:]), f"Fila {i}")
        finally:
            libro.close()


if __name__ == "__main__":
    unittest.main()
