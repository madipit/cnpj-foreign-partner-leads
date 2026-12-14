# -*- coding: utf-8 -*-
"""
cnpj_foreign_partner_leads.py  -  v0.2
Cambios v0.2: descarga con progreso (MB, %, MB/s cada 10 s), reanudacion donde se quedo y reintentos.

Que hace: busca en los datos abiertos del CNPJ (Receita Federal de Brasil) todas las
empresas con socio de China (y, opcionalmente, Hong Kong / Macao) y genera una base
de prospectos con estado, municipio, sector, tamano, e-mail, telefono, web probable
y el servicio de telecomunicaciones que podria encajar.

Donde ejecutar: SOLO en el PC personal (descarga ~6 GB de la Receita Federal).
NO ejecutar en un PC corporativo con restricciones de red (abre conexiones y descarga ~6 GB).

Requisitos: Python 3.9+ sin paquetes extra. Si esta instalado openpyxl, genera
ademas un .xlsx con varias pestanas; si no, solo CSV (se abren en Excel).

Uso:
  1) Descargar los ZIP de la Receita (Socios, Empresas, Estabelecimentos y tablas):
       python cnpj_foreign_partner_leads.py --baixar
  2) Procesar (si ya tienes los ZIP en la carpeta, basta este paso):
       python cnpj_foreign_partner_leads.py
  Opciones:
       --pasta CARPETA          carpeta de los ZIP (por defecto ./cnpj_zip)
       --saida CARPETA          carpeta de resultados (por defecto ./resultado)
       --paises REGEX           paises del socio (por defecto CHINA|HONG KONG|MACAU)
       --incluir-inativas       incluir empresas no activas
       --incluir-individuais    incluir empresario individual (excluido por defecto, LGPD)

Fuente: Receita Federal, Dados Abertos do CNPJ (layout oficial, CSV ';' latin-1).
"""
import argparse, csv, io, os, re, sys, zipfile, glob, time, base64
import urllib.request
from collections import defaultdict, Counter
from xml.etree import ElementTree

VERSION = "v0.2"
WEBDAV = "https://arquivos.receitafederal.gov.br/public.php/webdav/Dados/Cadastros/CNPJ"
DAV_FILES = "https://arquivos.receitafederal.gov.br/public.php/dav/files/{tok}/Dados/Cadastros/CNPJ/{mes}/"
TOKEN_POR_DEFECTO = "gn672Ad4CF8N6TK"   # token publico de la carpeta compartida de la Receita (no es credencial personal)
NECESARIOS = re.compile(r"^(Socios\d+|Empresas\d+|Estabelecimentos\d+|Paises|Municipios|Cnaes|Naturezas)\.zip$", re.I)

COL_SOCIOS = ["cnpj_basico", "identificador", "nome_socio", "cnpj_cpf", "qualificacao", "data_entrada",
              "pais", "rep_legal", "nome_rep", "qual_rep", "faixa_etaria"]
COL_EMPRESAS = ["cnpj_basico", "razao_social", "natureza", "qual_resp", "capital", "porte", "ente"]
COL_ESTAB = ["cnpj_basico", "cnpj_ordem", "cnpj_dv", "matriz_filial", "nome_fantasia", "situacao",
             "data_situacao", "motivo", "cidade_exterior", "pais", "data_inicio", "cnae", "cnae_sec",
             "tipo_logradouro", "logradouro", "numero", "complemento", "bairro", "cep", "uf", "municipio",
             "ddd1", "tel1", "ddd2", "tel2", "ddd_fax", "fax", "email", "sit_especial", "data_sit_especial"]

PORTE = {"00": "No informado", "01": "Microempresa", "03": "Pequena (EPP)", "05": "Mediana/Grande"}
FREEMAIL = re.compile(r"@(gmail|hotmail|outlook|live|yahoo|uol|bol|terra|ig|icloud|msn|qq|163|126|sina|sohu|foxmail|aliyun|yeah)\.", re.I)
CONTADOR = re.compile(r"contab|contador|contabil|escritorio|assessoria|fiscal|cont[ae]s", re.I)

# Division CNAE (2 digitos) -> (sector, servicio propuesto, encaje)
SECTORES = [
    ((61, 61), "Telecomunicaciones", "Transito IP, capacidad internacional, Remote Peering", "Alto"),
    ((62, 63), "TI / datos / cloud", "Colocation, DIA, transito IP, Cloud Connect", "Alto"),
    ((58, 60), "Medios / contenido", "Transito IP, CDN", "Alto"),
    ((64, 66), "Finanzas / seguros", "Capacidad dedicada Brasil-Asia, Ethernet, proteccion DDoS", "Alto"),
    ((26, 30), "Industria (electronica, maquinas, automocion)", "DIA con respaldo, Ethernet entre sedes, capacidad hacia Asia", "Medio"),
    ((35, 39), "Energia / utilities", "Ethernet, DIA, proteccion DDoS", "Medio"),
    ((49, 53), "Logistica / transporte", "DIA, Ethernet entre sedes", "Medio"),
    ((5, 9), "Mineria / petroleo", "DIA, capacidad hacia Asia", "Medio"),
    ((45, 47), "Comercio (importacion, mayorista, minorista, e-commerce)", "DIA, transito IP", "Medio"),
    ((10, 25), "Industria (otras)", "DIA, Ethernet", "Bajo"),
    ((31, 33), "Industria (otras)", "DIA, Ethernet", "Bajo"),
    ((41, 43), "Construccion", "DIA", "Bajo"),
    ((68, 82), "Servicios profesionales / inmobiliaria", "DIA", "Bajo"),
]
GRUPOS = r"HUAWEI|ZTE|ALIBABA|ALIYUN|TENCENT|BYTEDANCE|TIKTOK|KUAISHOU|KWAI|BAIDU|MEITUAN|KEETA|DIDI|99 TECNOLOGIA|WHALECO|TEMU|SHEIN|ROADGET|XIAOMI|LENOVO|HIKVISION|DAHUA|BYD|GREAT WALL|GWM|CHERY|SAIC|STATE GRID|CPFL|THREE GORGES|CTG BRASIL|SPIC|COSCO|CHINA MERCHANTS|CMOC|BANK OF CHINA|ICBC|CHINA CONSTRUCTION BANK|CCB|BOCOM|UNIONPAY|CHINA TELECOM|CHINA UNICOM|CHINA MOBILE|PCCW|SINOPEC|CNOOC|PETROCHINA|SINOCHEM|COFCO|JINKO|TRINA|LONGI|CANADIAN SOLAR|GOODWE|SUNGROW|CATL|ANT GROUP|ALIPAY"


def log(msg):
    print(time.strftime("%H:%M:%S"), msg, flush=True)


# ---------------------------------------------------------------- descarga
def _req(url, token, metodo="GET", cabeceras=None):
    r = urllib.request.Request(url, method=metodo)
    r.add_header("Authorization", "Basic " + base64.b64encode((token + ":").encode()).decode())
    for k, v in (cabeceras or {}).items():
        r.add_header(k, v)
    return urllib.request.urlopen(r, timeout=60)


def descargar_uno(url, dest, token, nombre, intentos=8):
    """Descarga con progreso, reanudacion (Range) y reintentos."""
    tmp = dest + ".part"
    for intento in range(1, intentos + 1):
        ya = os.path.getsize(tmp) if os.path.exists(tmp) else 0
        cab = {"Range": f"bytes={ya}-"} if ya else {}
        try:
            with _req(url, token, "GET", cab) as resp:
                total = resp.headers.get("Content-Length")
                total = int(total) + (ya if resp.status == 206 else 0) if total else None
                if ya and resp.status != 206:       # el servidor no reanuda: empezar de cero
                    ya = 0
                modo = "ab" if ya else "wb"
                hecho, t0, t_ult = ya, time.time(), 0
                with open(tmp, modo) as out:
                    while True:
                        b = resp.read(1 << 20)
                        if not b:
                            break
                        out.write(b); hecho += len(b)
                        ahora = time.time()
                        if ahora - t_ult >= 10:
                            vel = (hecho - ya) / max(ahora - t0, 1) / 1e6
                            pct = f" de {total/1e6:,.0f} MB ({100*hecho/total:.0f} %)" if total else ""
                            print(f"    {nombre}: {hecho/1e6:,.0f} MB{pct} - {vel:.1f} MB/s", flush=True)
                            t_ult = ahora
            if zipfile.is_zipfile(tmp):
                os.replace(tmp, dest)
                log(f"  OK {nombre} ({os.path.getsize(dest)/1e6:,.0f} MB)")
                return
            raise IOError("ZIP incompleto")
        except Exception as e:
            espera = min(60, 5 * intento)
            log(f"  {nombre}: fallo ({e}). Reintento {intento}/{intentos} en {espera} s (continua donde se quedo)...")
            time.sleep(espera)
    sys.exit(f"No se pudo descargar {nombre} tras {intentos} intentos. Vuelve a ejecutar mas tarde: retoma donde se quedo.")


def baixar(pasta, token):
    os.makedirs(pasta, exist_ok=True)
    ns = {"d": "DAV:"}
    log("Consultando la carpeta de la Receita (WebDAV)...")
    raiz = ElementTree.fromstring(_req(WEBDAV + "/", token, "PROPFIND", {"Depth": "1"}).read())
    meses = sorted(m.group(1) for h in raiz.findall("d:response/d:href", ns)
                   for m in [re.search(r"(\d{4}-\d{2})/?$", h.text or "")] if m)
    if not meses:
        sys.exit("No encuentro carpetas AAAA-MM. Abre https://arquivos.receitafederal.gov.br/ > Dados > Cadastros > CNPJ, "
                 "copia el codigo que aparece tras /index.php/s/ y pasalo con --token.")
    mes = meses[-1]
    lista = ElementTree.fromstring(_req(f"{WEBDAV}/{mes}/", token, "PROPFIND", {"Depth": "1"}).read())
    zips = [m.group(1) for h in lista.findall("d:response/d:href", ns)
            for m in [re.search(r"/([^/]+\.zip)$", h.text or "", re.I)] if m]
    zips = [z for z in zips if NECESARIOS.match(z)]
    log(f"Mes {mes}: {len(zips)} archivos necesarios.")
    with open(os.path.join(pasta, "MES_BASE.txt"), "w") as f:
        f.write(mes)
    for z in zips:
        dest = os.path.join(pasta, z)
        if os.path.exists(dest) and zipfile.is_zipfile(dest):
            log(f"  ya existe {z}")
            continue
        descargar_uno(DAV_FILES.format(tok=token, mes=mes) + z, dest, token, z)
    log("Descarga terminada.")


# ---------------------------------------------------------------- lectura
def filas_zip(ruta, ncol):
    with zipfile.ZipFile(ruta) as z:
        for nombre in z.namelist():
            with z.open(nombre) as fb:
                for fila in csv.reader(io.TextIOWrapper(fb, encoding="latin-1", newline=""), delimiter=";", quotechar='"'):
                    if len(fila) >= ncol:
                        yield fila


def zips(pasta, prefijo):
    r = sorted(glob.glob(os.path.join(pasta, prefijo + "*.zip")), key=lambda p: p.lower())
    return [p for p in r if re.match(prefijo + r"\d*\.zip$", os.path.basename(p), re.I)]


def tabla(pasta, nombre):
    rutas = zips(pasta, nombre)
    if not rutas:
        sys.exit(f"Falta {nombre}.zip en {pasta}. Ejecuta antes con --baixar o copia los ZIP de la Receita.")
    return {f[0].strip(): f[1].strip() for f in filas_zip(rutas[0], 2)}


def sector(cnae):
    try:
        d = int(cnae[:2])
    except ValueError:
        return ("Sin clasificar", "DIA", "Bajo")
    for (a, b), s, serv, enc in SECTORES:
        if a <= d <= b:
            return (s, serv, enc)
    return ("Otros", "DIA", "Bajo")


def tamano(porte, capital):
    if porte == "05":
        return "Grande" if capital >= 10_000_000 else "Mediana"
    return PORTE.get(porte, "No informado")


def web_probable(email):
    if not email or "@" not in email or FREEMAIL.search(email):
        return ""
    dom = email.split("@", 1)[1].strip().lower()
    return "" if CONTADOR.search(dom) else "www." + dom


def principal(a):
    pasta, saida = a.pasta, a.saida
    for p in ("Socios", "Empresas", "Estabelecimentos"):
        if not zips(pasta, p):
            sys.exit(f"No hay {p}*.zip en '{pasta}'. Ejecuta: python {os.path.basename(__file__)} --baixar")
    os.makedirs(saida, exist_ok=True)
    mes = open(os.path.join(pasta, "MES_BASE.txt")).read().strip() if os.path.exists(os.path.join(pasta, "MES_BASE.txt")) else "desconocido"

    paises = tabla(pasta, "Paises")
    rx = re.compile(a.paises, re.I)
    cod = {k: v for k, v in paises.items() if rx.search(v) and not re.search(r"TAIWAN|FORMOSA", v, re.I)}
    if not cod:
        sys.exit(f"Ningun pais coincide con '{a.paises}' en la tabla Paises.")
    log("Paises del socio: " + ", ".join(f"{k}={v}" for k, v in cod.items()))
    munic = tabla(pasta, "Municipios")
    cnaes = tabla(pasta, "Cnaes")
    natur = tabla(pasta, "Naturezas")

    # 1) Socios -> CNPJ basicos con socio chino
    soc = defaultdict(lambda: {"n": 0, "pj": set(), "tipo": set(), "pais": set()})
    for ruta in zips(pasta, "Socios"):
        log(f"Leyendo {os.path.basename(ruta)}")
        for f in filas_zip(ruta, len(COL_SOCIOS)):
            p = f[6].strip()
            if p in cod:
                s = soc[f[0]]
                s["n"] += 1
                s["pais"].add(cod[p])
                if f[1] == "1":                       # socio persona juridica: nombre de empresa (no es dato personal)
                    s["pj"].add(f[2].strip())
                    s["tipo"].add("Empresa extranjera")
                else:
                    s["tipo"].add("Persona fisica")
    log(f"CNPJ con socio de {'/'.join(cod.values())}: {len(soc)}")

    # 2) Empresas
    emp = {}
    for ruta in zips(pasta, "Empresas"):
        log(f"Leyendo {os.path.basename(ruta)}")
        for f in filas_zip(ruta, len(COL_EMPRESAS)):
            if f[0] in soc:
                try:
                    cap = float(f[4].replace(".", "").replace(",", "."))
                except ValueError:
                    cap = 0.0
                emp[f[0]] = {"razao": f[1].strip(), "natureza": f[2].strip(), "capital": cap, "porte": f[5].strip()}

    # 3) Establecimientos
    est = defaultdict(list)
    for ruta in zips(pasta, "Estabelecimentos"):
        log(f"Leyendo {os.path.basename(ruta)}")
        for f in filas_zip(ruta, len(COL_ESTAB)):
            if f[0] in emp:
                if f[5] != "02" and not a.incluir_inativas:
                    continue
                est[f[0]].append(f)

    filas, unidades = [], []
    excl_ind = 0
    for b, e in emp.items():
        if not est.get(b):
            continue
        if e["natureza"] in ("2135",) and not a.incluir_individuais:   # empresario individual (LGPD)
            excl_ind += 1
            continue
        lista = est[b]
        mat = next((x for x in lista if x[3] == "1"), lista[0])
        sec, serv, enc = sector(mat[11])
        email = mat[27].strip().lower()
        tels = [f"({x[21].strip()}) {x[22].strip()}" for x in [mat] if x[22].strip()]
        if mat[24].strip():
            tels.append(f"({mat[23].strip()}) {mat[24].strip()}")
        ufs = sorted({x[19] for x in lista if x[19]})
        grupo = re.search(GRUPOS, e["razao"] + " " + " ".join(soc[b]["pj"]), re.I)
        filas.append({
            "CNPJ": f"{b}{mat[1]}{mat[2]}",
            "Razon social": e["razao"],
            "Nombre comercial": mat[4].strip(),
            "Grupo conocido": grupo.group(0).upper() if grupo else "",
            "Socio de": "/".join(sorted(soc[b]["pais"])),
            "Tipo de socio": "/".join(sorted(soc[b]["tipo"])),
            "Socio empresa (matriz)": " | ".join(sorted(soc[b]["pj"]))[:300],
            "Estado (UF)": mat[19],
            "Municipio": munic.get(mat[20], mat[20]),
            "Estados con unidades": ", ".join(ufs),
            "N. unidades activas": len(lista),
            "CNAE": mat[11],
            "Actividad": cnaes.get(mat[11], ""),
            "Sector": sec,
            "Servicio sugerido": serv,
            "Encaje": enc,
            "Tamano": tamano(e["porte"], e["capital"]),
            "Porte Receita": PORTE.get(e["porte"], e["porte"]),
            "Capital social (R$)": round(e["capital"], 2),
            "Naturaleza juridica": natur.get(e["natureza"], e["natureza"]),
            "Inicio de actividad": mat[10],
            "E-mail": email,
            "Aviso e-mail": ("Posible e-mail de gestoria/contable" if email and CONTADOR.search(email.split("@")[-1])
                             else ("E-mail generico (gmail, qq...)" if email and FREEMAIL.search(email) else "")),
            "Web probable (dominio del e-mail)": web_probable(email),
            "Telefono": " / ".join(tels),
            "Situacion": "Activa" if mat[5] == "02" else f"Codigo {mat[5]}",
        })
        for x in lista:
            unidades.append({"CNPJ": f"{b}{x[1]}{x[2]}", "Razon social": e["razao"],
                             "Matriz/Filial": "Matriz" if x[3] == "1" else "Filial",
                             "Estado (UF)": x[19], "Municipio": munic.get(x[20], x[20]),
                             "CNAE": x[11], "E-mail": x[27].strip().lower()})

    orden = {"Alto": 0, "Medio": 1, "Bajo": 2}
    filas.sort(key=lambda r: (orden[r["Encaje"]], -r["Capital social (R$)"]))

    hoy = time.strftime("%Y%m%d")
    def guardar(nombre, datos):
        ruta = os.path.join(saida, nombre)
        if datos:
            with open(ruta, "w", newline="", encoding="utf-8-sig") as fo:
                w = csv.DictWriter(fo, fieldnames=list(datos[0].keys()), delimiter=";")
                w.writeheader(); w.writerows(datos)
        return ruta
    r1 = guardar(f"Empresas_Chinas_BR_{hoy}.csv", filas)
    r2 = guardar(f"Unidades_Chinas_BR_{hoy}.csv", unidades)

    por_uf = Counter(r["Estado (UF)"] for r in filas)
    por_sec = Counter((r["Sector"], r["Encaje"]) for r in filas)
    por_tam = Counter(r["Tamano"] for r in filas)
    con_mail = sum(1 for r in filas if r["E-mail"])

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        wb = Workbook(); ws = wb.active; ws.title = "Empresas"
        cab = list(filas[0].keys()) if filas else ["Sin resultados"]
        ws.append(cab)
        for r in filas:
            ws.append([r[c] for c in cab])
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
        for nombre, cont in (("Por estado", por_uf), ("Por tamano", por_tam)):
            h = wb.create_sheet(nombre); h.append([nombre.replace("Por ", "").capitalize(), "Empresas"])
            for k, v in cont.most_common():
                h.append([k, v])
        h = wb.create_sheet("Por sector"); h.append(["Sector", "Encaje", "Empresas"])
        for (s, e), v in sorted(por_sec.items(), key=lambda x: (orden[x[0][1]], -x[1])):
            h.append([s, e, v])
        h = wb.create_sheet("Criterios")
        for t in [
            f"Fuente: Receita Federal de Brasil, Dados Abertos do CNPJ, base {mes}. Generado con {os.path.basename(__file__)} {VERSION} el {time.strftime('%d/%m/%Y')}.",
            f"Seleccion: empresas con al menos un socio cuyo pais es {', '.join(cod.values())}. Solo activas" + ("" if not a.incluir_inativas else " e inactivas") + ".",
            "Excluido por defecto: empresario individual (dato personal). No se publican nombres de socios persona fisica.",
            "Tamano: la Receita no publica numero de empleados. Se usa el porte (ME, EPP, Demais) y el capital social: Demais con capital >= R$ 10 M = Grande.",
            "Sector y servicio sugerido: deducidos del CNAE principal. Estimacion a validar.",
            "Web probable: dominio del e-mail registrado, si no es correo generico ni de gestoria. PROBABLE, no comprobado.",
            "E-mail y telefono: los registrados en la Receita; a menudo son de la gestoria contable. Revisar antes de contactar.",
            "Siguiente paso: cruzar con el CRM para quitar cuentas que ya tienen propietario.",
        ]:
            h.append([t])
        h.column_dimensions["A"].width = 140
        r3 = os.path.join(saida, f"Empresas_Chinas_BR_{hoy}.xlsx"); wb.save(r3)
    except ImportError:
        r3 = "(openpyxl no instalado: solo CSV)"

    print()
    print(f"Base Receita: {mes}")
    print(f"Empresas con socio de {'/'.join(cod.values())}: {len(filas)}  (excluidos empresarios individuales: {excl_ind})")
    print(f"Con e-mail: {con_mail}")
    print("Por tamano: " + ", ".join(f"{k} {v}" for k, v in por_tam.most_common()))
    print("Por encaje: " + ", ".join(f"{k} {sum(v for (s, e), v in por_sec.items() if e == k)}" for k in ("Alto", "Medio", "Bajo")))
    print("Top estados: " + ", ".join(f"{k} {v}" for k, v in por_uf.most_common(8)))
    print(f"\nSalida:\n  {r1}\n  {r2}\n  {r3}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Empresas con socio chino en Brasil (datos abiertos CNPJ).")
    ap.add_argument("--pasta", default="cnpj_zip")
    ap.add_argument("--saida", default="resultado")
    ap.add_argument("--baixar", action="store_true", help="descargar los ZIP necesarios de la Receita")
    ap.add_argument("--token", default=TOKEN_POR_DEFECTO)
    ap.add_argument("--paises", default=r"CHINA|HONG KONG|MACAU")
    ap.add_argument("--incluir-inativas", action="store_true")
    ap.add_argument("--incluir-individuais", action="store_true")
    a = ap.parse_args()
    if a.baixar:
        baixar(a.pasta, a.token)
    principal(a)
