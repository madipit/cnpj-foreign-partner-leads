"""
make_sample_zips.py - Crea un mini conjunto ficticio con el layout oficial del CNPJ
(CSV ';' latin-1 sin cabecera, dentro de ZIP) para probar el script sin descargar 6 GB.

Uso:
  python make_sample_zips.py sample-zip
  python cnpj_foreign_partner_leads.py --pasta sample-zip --saida resultado
"""
import os
import sys
import zipfile

dest = sys.argv[1] if len(sys.argv) > 1 else "sample-zip"
os.makedirs(dest, exist_ok=True)


def z(nombre, filas):
    datos = "\n".join(";".join(f'"{c}"' for c in f) for f in filas) + "\n"
    with zipfile.ZipFile(os.path.join(dest, nombre + ".zip"), "w") as zf:
        zf.writestr(nombre + ".CSV", datos.encode("latin-1"))


z("Paises", [["160", "CHINA"], ["105", "BRASIL"]])
z("Municipios", [["7107", "SAO PAULO"]])
z("Cnaes", [["6201501", "Desenvolvimento de programas de computador sob encomenda"], ["4649499", "Comercio atacadista"]])
z("Naturezas", [["2062", "Sociedade Empresaria Limitada"]])
z("Socios0", [["11111111", "1", "EXAMPLE HOLDING LTD", "", "37", "20200101", "160", "", "", "", ""],
              ["22222222", "2", "PESSOA EXEMPLO", "***123***", "49", "20190101", "160", "", "", "", "4"],
              ["33333333", "2", "OUTRA PESSOA", "***999***", "49", "20190101", "105", "", "", "", "4"]])
z("Empresas0", [["11111111", "EXAMPLE TECNOLOGIA LTDA", "2062", "49", "1000000,00", "05", ""],
                ["22222222", "EXEMPLO COMERCIO LTDA", "2062", "49", "50000,00", "01", ""]])
z("Estabelecimentos0", [
    ["11111111", "0001", "00", "1", "EXAMPLE TECH", "02", "20200101", "", "", "", "20200101", "6201501", "", "RUA", "EXEMPLO",
     "100", "", "CENTRO", "01000000", "SP", "7107", "11", "40000000", "", "", "", "", "contato@example.com", "", ""],
    ["22222222", "0001", "00", "1", "", "02", "20190101", "", "", "", "20190101", "4649499", "", "RUA", "TESTE",
     "1", "", "CENTRO", "01000000", "SP", "7107", "11", "30000000", "", "", "", "", "vendas@example.org", "", ""]])
print("Mini conjunto CNPJ ficticio en", dest)
