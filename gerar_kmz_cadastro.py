"""Gera o KMZ do Cadastro de Terrenos a partir da planilha Excel (aba 'Cadastro') ou de um CSV.

Reproduz o resultado do passo a passo do Google Earth (importar CSV + modelo de cor por Status):
- pastas por Status Direcional, na ordem em que aparecem na planilha;
- ícone "donut" colorido por status (mesmas cores do KMZ de 09/11/2026);
- balão com os 13 campos; coordenadas e área como no KMZ de exemplo.

Uso:  python gerar_kmz_cadastro.py [planilha.xlsx] [saida.kmz]
Tudo local: nada é enviado para fora.
"""
import csv
import datetime as dt
import glob
import math
import os
import re
import statistics
import struct
import sys
import unicodedata
import warnings
import zipfile
import zlib
from xml.sax.saxutils import escape

import openpyxl

warnings.filterwarnings("ignore", category=UserWarning)

PASTA = os.path.dirname(os.path.abspath(__file__))

# (nome do campo no KML, título exibido, coluna da planilha, tipo)
CAMPOS = [
    ("Nome_do_Terreno", "Nome do Terreno", "Nome do Terreno", "string"),
    ("Status_Direcional", "Status Direcional", "Status Direcional", "string"),
    ("Regional", "Regional", "Regional", "string"),
    ("Empresa", "Empresa", "Empresa", "string"),
    ("Endereço", "Endereço", "Endereço", "string"),
    ("Área__m²_", "Área (m²)", "Área (m²)", "double"),
    ("Latitude", "Latitude", "Latitude", "string"),
    ("Longitude", "Longitude", "Longitude", "string"),
    ("Data__Cadastro", "Data \nCadastro", "Data \nCadastro", "string"),
    ("Observação", "Observação", "Observação", "string"),
    ("RESP__DIRECIONAL", "RESP. DIRECIONAL", "RESP. DIRECIONAL", "string"),
]

# Cores KML (aabbggrr) iguais às do KMZ de exemplo (modelo de cor do Earth por Status)
CORES = {
    "ENTREGUE": "ff22ff00",
    "ASSINADO": "ff22ff00",
    "PARADO": "ff22ff00",
    "ESCRITURADO": "ff00ff22",
    "DISTRATADO": "ffff8800",
    "DESCARTADO": "ffff0000",
    "ANÁLISE": "ff00ffee",
    "CADASTRO": "ffeeff00",
    "ASSINATURA": "ff0088ff",
    "QUENTE": "ff0000ff",
    "OPCIONADO": "ff0044ff",
    # Saúde do Monday (Cadastro novo)
    "EM ANDAMENTO": "ff00ffee",
    "IMPASSE / TRAVADO": "ff0088ff",
}
COR_PADRAO = "ffffffff"  # status novo ainda sem cor definida
ICONE = "files/donut.png"


def _png_donut(tam=32):
    """Gera um PNG RGBA 32x32 de anel branco suave (biblioteca padrão pura, 100% offline).

    O Google Earth multiplica os pixels brancos pela <color> do <IconStyle> de cada status.
    """
    cx = cy = (tam - 1) / 2.0
    r_int, r_ext = tam * 0.18, tam * 0.40
    linhas_raw = bytearray()
    for y in range(tam):
        linhas_raw.append(0)  # filtro PNG None
        for x in range(tam):
            d = math.hypot(x - cx, y - cy)
            # Suavização de 1.2 px nas bordas interna e externa
            a_ext = max(0.0, min(1.0, (r_ext + 0.6 - d) / 1.2))
            a_int = max(0.0, min(1.0, (d - (r_int - 0.6)) / 1.2))
            alfa = int(round(255 * a_ext * a_int))
            linhas_raw.extend((255, 255, 255, alfa))

    def bloco(tag, dados):
        crc = zlib.crc32(tag + dados) & 0xFFFFFFFF
        return struct.pack(">I", len(dados)) + tag + dados + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", tam, tam, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(linhas_raw), 9)
    return b"\x89PNG\r\n\x1a\n" + bloco(b"IHDR", ihdr) + bloco(b"IDAT", idat) + bloco(b"IEND", b"")


def achar_planilha():
    arqs = [f for f in glob.glob(os.path.join(PASTA, "*.xlsx")) if not os.path.basename(f).startswith("~$")]
    if not arqs:
        raise ValueError("Nenhum arquivo .xlsx encontrado na pasta.")
    return max(arqs, key=os.path.getmtime)


def txt(v):
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def num_coord(v):
    try:
        return float(str(v).replace("°", "").replace(",", ".").strip())
    except ValueError:
        return None


def area(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        return repr(int(v)) if float(v).is_integer() else repr(float(v))
    s = str(v).strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")  # 14.297,47
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")  # 45.000
    try:
        f = float(s)
        return str(int(f)) if f.is_integer() else repr(f)
    except ValueError:
        return ""  # texto no lugar de número: o campo é "double"


def _norm(c):
    c = unicodedata.normalize("NFKD", str(c or "")).encode("ascii", "ignore").decode()
    return " ".join(c.lower().split())


def _linhas_csv(caminho):
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(caminho, encoding=enc, newline="") as f:
                texto = f.read()
            break
        except UnicodeDecodeError:
            continue
    primeira = texto.splitlines()[0] if texto else ""
    sep = ";" if primeira.count(";") >= primeira.count(",") else ","
    return csv.reader(texto.splitlines(), delimiter=sep)


def _linhas_xlsx(planilha):
    wb = openpyxl.load_workbook(planilha, read_only=True, data_only=True)
    try:
        nomes = {_norm(n): n for n in wb.sheetnames}
        ws = wb[nomes["cadastro"]] if "cadastro" in nomes else wb[wb.sheetnames[0]]
        for linha in ws.iter_rows(values_only=True):
            yield linha
    finally:
        wb.close()


def ler(planilha):
    """Aceita Excel (aba 'Cadastro') ou CSV. Acha a linha de títulos pelo 'Nome do Terreno'."""
    if planilha.lower().endswith(".csv"):
        linhas = _linhas_csv(planilha)
    else:
        linhas = _linhas_xlsx(planilha)
    cab = None
    for _ in range(10):
        try:
            r = next(linhas)
        except StopIteration:
            break
        if any(_norm(c) == "nome do terreno" for c in r):
            cab = [_norm(c) for c in r]
            break
    if cab is None:
        if hasattr(linhas, "close"):
            linhas.close()
        raise ValueError('Coluna "Nome do Terreno" não encontrada nas primeiras linhas do arquivo.')
    idx = {}
    for _, _, col, _ in CAMPOS:
        alvo = _norm(col)
        idx[col] = next((i for i, c in enumerate(cab) if c == alvo), None)
    faltam = [c for c in ("Nome do Terreno", "Status Direcional", "Latitude", "Longitude") if idx[c] is None]
    if faltam:
        if hasattr(linhas, "close"):
            linhas.close()
        raise ValueError("Colunas obrigatórias não encontradas: " + ", ".join(faltam))
    idx["Município"] = next((i for i, c in enumerate(cab) if c == "municipio"), None)
    return linhas, idx


def cel(r, i):
    return r[i] if i is not None and i < len(r) else None


def data_txt(v):
    """Data no formato dd/mm/aaaa; aceita data do Excel, texto ou o número serial que o Excel gera no CSV."""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    s = str(v).strip() if v is not None else ""
    try:
        n = float(s.replace(",", "."))
        if 20000 < n < 80000:
            return (dt.date(1899, 12, 30) + dt.timedelta(days=int(n))).strftime("%d/%m/%Y")
    except ValueError:
        pass
    return s


# Região (Brasil, com folga): fora disso é erro de digitação (zerado, lat/lon trocados, oceano distante)
BRASIL = (-34.5, 5.6, -74.5, -33.5)  # lat_min, lat_max, lon_min, lon_max
DIST_MAX_KM = None  # desligado: terrenos longe do centro do município são mantidos (use ex. 100 para filtrar)
# Modo leve: todos os status aparecem conforme o zoom (quadrantes com Region/LOD).
# (tamanho do quadrante em graus, pixels mínimos que o quadrante precisa ocupar na tela para aparecer)
# Quanto MAIOR o número de pixels, mais perto o usuário precisa estar. 0.1 grau ~ 11 km.
NIVEIS = {"DESCARTADO": (0.1, 600), "ANÁLISE": (0.1, 300)}
NIVEL_PADRAO = (0.1, 300)  # demais status (grupo "OUTROS")
# Posição do controle (1 = mais longe ... 10 = mais perto) -> multiplicador: cada 2 pontos dobram a exigência
ZOOM_PADRAO = {"DESCARTADO": 8, "ANÁLISE": 7, "OUTROS": 4}


def fator(pos):
    return 2 ** ((pos - 4) / 2)
# Aglutinação: com o zoom afastado, em vez de centenas de pontos aparece UM círculo por região (0,5 grau ~ 55 km)
# com o número de terrenos; ao aproximar, ele some e surgem os terrenos individuais.
FATOR_AGLUTINAR = 5  # região aglutinada = 5x o tamanho do quadrante individual
AGLUTINAR_MIN_LOD = 48  # pixels mínimos da região aglutinada para ela aparecer (abaixo disso: nada, evita poluição)


def km(a, b):
    return math.hypot((a[0] - b[0]) * 111.0, (a[1] - b[1]) * 111.0 * math.cos(math.radians(a[0])))


def _placemarks(k, grupo, estilo, schema_id, regiao=None):
    for nome, d, lat, lon in grupo:
        k.append("\t\t\t<Placemark>")
        # estilo compartilhado por status (um só no arquivo, em vez de um por terreno): arquivo menor e mais leve
        k.append(f"\t\t\t\t<name>{escape(nome)}</name>\n\t\t\t\t<styleUrl>#{estilo}</styleUrl>")
        k.append(f'\t\t\t\t<ExtendedData>\n\t\t\t\t\t<SchemaData schemaUrl="#{schema_id}">')
        for (kml, _, _, _), v in zip(CAMPOS, d):
            k.append(f'\t\t\t\t\t\t<SimpleData name="{kml}">{escape(v)}</SimpleData>')
        k.append("\t\t\t\t\t</SchemaData>\n\t\t\t\t</ExtendedData>")
        k.append(f"\t\t\t\t<Point>\n\t\t\t\t\t<coordinates>{lon:.6f},{lat:.6f},0</coordinates>\n\t\t\t\t</Point>")
        if regiao:
            k.append("\t\t\t\t" + regiao)
        k.append("\t\t\t</Placemark>")


def gerar(planilha, saida, log=print, leve=True, zoom=None):
    """Gera o KMZ. Devolve dict com as contagens."""
    hoje = dt.date.today().strftime("%d.%m.%Y")
    base = f"Cadastro Terrenos {hoje}"
    log("Lendo a planilha (pode levar um minuto)...")

    linhas, idx = ler(planilha)
    pastas = {}  # status -> lista de placemarks (ordem de aparição)
    sem_coord, sem_status, fora_brasil, longe, todos, total = [], [], [], [], [], 0
    for r in linhas:
        nome = txt(cel(r, idx["Nome do Terreno"]))
        if not nome:
            continue
        total += 1
        status = txt(cel(r, idx["Status Direcional"]))
        lat = num_coord(cel(r, idx["Latitude"]))
        lon = num_coord(cel(r, idx["Longitude"]))
        if lat is None or lon is None or not (-90 <= lat <= 90 and -180 <= lon <= 180):
            sem_coord.append(nome)
            continue
        if not status:
            sem_status.append(nome)
            continue
        d = []
        for kml, _, col, tipo in CAMPOS:
            v = cel(r, idx[col])
            d.append(area(v) if tipo == "double" else data_txt(v) if col.startswith("Data") else txt(v))
        # Latitude/Longitude no balão: texto com ° como no KMZ de exemplo
        d[6] = f"{lat:.6f}°"
        d[7] = f"{lon:.6f}°"
        mun = txt(cel(r, idx["Município"]))
        if not (BRASIL[0] <= lat <= BRASIL[1] and BRASIL[2] <= lon <= BRASIL[3]):
            fora_brasil.append(f"{nome}  (lat {lat}, lon {lon})")
            continue
        todos.append((nome, status, d, lat, lon, mun))

    # Distância até a mediana dos demais terrenos do mesmo município
    por_mun = {}
    for t in todos:
        por_mun.setdefault(t[5], []).append(t)
    centros = {m: (statistics.median(t[3] for t in l), statistics.median(t[4] for t in l))
               for m, l in por_mun.items() if m and len(l) >= 5}
    for nome, status, d, lat, lon, mun in todos:
        c = centros.get(mun)
        if DIST_MAX_KM and c and km(c, (lat, lon)) > DIST_MAX_KM:
            longe.append(f"{nome}  ({mun}, a {km(c, (lat, lon)):.0f} km do centro do município)")
            continue
        pastas.setdefault(status, []).append((nome, d, lat, lon))

    novos = [s for s in pastas if s.upper() not in CORES]
    letras = "".join("D" if c[3] == "double" else "S" for c in CAMPOS)
    schema_id = f"S_{base.replace(' ', '_').replace('.', '_')}_{letras}"
    nome_schema = base

    k = ['<?xml version="1.0" encoding="UTF-8"?>',
         '<kml xmlns="http://www.opengis.net/kml/2.2" xmlns:gx="http://www.google.com/kml/ext/2.2" '
         'xmlns:kml="http://www.opengis.net/kml/2.2" xmlns:atom="http://www.w3.org/2005/Atom">',
         "<Document>", f"\t<name>{escape(base)}.csv</name>",
         f'\t<Schema name="{escape(nome_schema)}" id="{schema_id}">']
    for kml, titulo, _, tipo in CAMPOS:
        k.append(f'\t\t<SimpleField type="{tipo}" name="{kml}">')
        k.append(f"\t\t\t<displayName>&lt;b&gt;{escape(titulo)}&lt;/b&gt;</displayName>")
        k.append("\t\t</SimpleField>")
    k.append("\t</Schema>")
    balao = '<table border="0">\n' + "".join(
        f"  <tr><td><b>{titulo}</b></td><td>$[{nome_schema}/{kml}]</td></tr>\n" for kml, titulo, _, _ in CAMPOS
    ) + "</table>\n"
    estilos = {}
    for i, status in enumerate(pastas):
        cor = CORES.get(status.upper(), COR_PADRAO)
        estilos[status] = f"st{i}"
        k.append(f'\t<Style id="ag{i}">\n\t\t<IconStyle>\n\t\t\t<color>{cor}</color>\n\t\t\t<colorMode>normal</colorMode>\n'
                 f"\t\t\t<scale>1.6</scale>\n\t\t\t<Icon>\n\t\t\t\t<href>{ICONE}</href>\n\t\t\t</Icon>\n\t\t</IconStyle>\n"
                 f"\t\t<LabelStyle>\n\t\t\t<scale>1.1</scale>\n\t\t</LabelStyle>\n\t</Style>")
        k.append(f'\t<Style id="st{i}">\n\t\t<IconStyle>\n\t\t\t<color>{cor}</color>\n\t\t\t<colorMode>normal</colorMode>\n'
                 f"\t\t\t<Icon>\n\t\t\t\t<href>{ICONE}</href>\n\t\t\t</Icon>\n\t\t</IconStyle>\n"
                 f"\t\t<LineStyle>\n\t\t\t<color>{cor}</color>\n\t\t\t<colorMode>normal</colorMode>\n\t\t</LineStyle>\n"
                 f"\t\t<PolyStyle>\n\t\t\t<color>{cor}</color>\n\t\t\t<colorMode>normal</colorMode>\n\t\t</PolyStyle>\n"
                 f"\t\t<BalloonStyle>\n\t\t\t<text><![CDATA[{balao}]]></text>\n\t\t</BalloonStyle>\n\t</Style>")
    k.append(f'\t<Folder id="layer 0">\n\t\t<name>{escape(base)}</name>')
    agl = []  # círculos de aglutinação (vão numa pasta à parte, para não misturar com os terrenos)
    for status, itens in pastas.items():
        k.append(f"\t\t<Folder>\n\t\t\t<name>{escape(status)}</name>")
        # terrenos direto na pasta da Saúde; no modo leve cada terreno leva o seu Region (zoom) do quadrante
        if not leve:
            _placemarks(k, itens, estilos[status], schema_id)
            k.append("\t\t</Folder>")
            continue
        celula, min_lod = NIVEIS.get(status.upper(), NIVEL_PADRAO)
        grupo_zoom = status.upper() if status.upper() in NIVEIS else "OUTROS"
        pos = (zoom or ZOOM_PADRAO).get(grupo_zoom, ZOOM_PADRAO[grupo_zoom])
        min_lod = int(min_lod * fator(pos))  # parâmetro do usuário: maior = só aparece mais de perto
        grossos = {}  # região aglutinada -> quadrante individual -> terrenos
        for it in itens:
            fi, fj = math.floor(it[2] / celula), math.floor(it[3] / celula)
            grossos.setdefault((fi // FATOR_AGLUTINAR, fj // FATOR_AGLUTINAR), {}).setdefault((fi, fj), []).append(it)
        for (gi, gj), finos in grossos.items():
            gc = celula * FATOR_AGLUTINAR
            gs, gw = gi * gc, gj * gc
            todos_g = [it for g in finos.values() for it in g]
            clat = sum(it[2] for it in todos_g) / len(todos_g)
            clon = sum(it[3] for it in todos_g) / len(todos_g)
            agl.append(f"\t\t\t<Placemark>\n\t\t\t\t<name>{len(todos_g)}</name>\n\t\t\t\t<styleUrl>#ag{estilos[status][2:]}</styleUrl>\n"
                       f"\t\t\t\t<description>{escape(status)}: {len(todos_g)} terreno(s). Aproxime o zoom para ver cada um.</description>\n"
                       f"\t\t\t\t<Region>\n\t\t\t\t\t<LatLonAltBox><north>{gs + gc:.2f}</north><south>{gs:.2f}</south>"
                       f"<east>{gw + gc:.2f}</east><west>{gw:.2f}</west></LatLonAltBox>\n"
                       f"\t\t\t\t\t<Lod><minLodPixels>{AGLUTINAR_MIN_LOD}</minLodPixels>"
                       f"<maxLodPixels>{min_lod * FATOR_AGLUTINAR}</maxLodPixels></Lod>\n\t\t\t\t</Region>\n"
                       f"\t\t\t\t<Point>\n\t\t\t\t\t<coordinates>{clon:.6f},{clat:.6f},0</coordinates>\n\t\t\t\t</Point>\n"
                       f"\t\t\t</Placemark>")
            for (fi, fj), grupo in finos.items():
                s_, w_ = fi * celula, fj * celula
                regiao = (f"<Region>\n\t\t\t\t\t<LatLonAltBox><north>{s_ + celula:.2f}</north><south>{s_:.2f}</south>"
                          f"<east>{w_ + celula:.2f}</east><west>{w_:.2f}</west></LatLonAltBox>\n"
                          f"\t\t\t\t\t<Lod><minLodPixels>{min_lod}</minLodPixels><maxLodPixels>-1</maxLodPixels></Lod>\n"
                          f"\t\t\t\t</Region>")
                _placemarks(k, grupo, estilos[status], schema_id, regiao)
        k.append("\t\t</Folder>")
    if agl:
        k.append("\t\t<Folder>\n\t\t\t<name>Aglutinação (zoom afastado)</name>")
        k.extend(agl)
        k.append("\t\t</Folder>")
    k.append("\t</Folder>\n</Document>\n</kml>\n")

    log("Gravando o KMZ...")
    with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("doc.kml", "\n".join(k).encode("utf-8"))
        z.writestr(ICONE, _png_donut())

    log(f"Terrenos na planilha: {total}")
    log(f"No KMZ: {sum(len(v) for v in pastas.values())}")
    for s_, v in pastas.items():
        log(f"   {s_}: {len(v)}")
    log(f"Fora do KMZ - sem coordenada: {len(sem_coord)}; sem status: {len(sem_status)}; "
        f"fora do Brasil/zerada: {len(fora_brasil)}; longe do município: {len(longe)}")
    if novos:
        log("ATENÇÃO - status sem cor definida (ficaram brancos): " + ", ".join(novos))
    return {"total": total, "no_kmz": sum(len(v) for v in pastas.values()),
            "sem_coord": len(sem_coord), "sem_status": len(sem_status), "fora_brasil": len(fora_brasil), "novos": novos}


def main():
    try:
        planilha = sys.argv[1] if len(sys.argv) > 1 else achar_planilha()
        hoje = dt.date.today().strftime("%d.%m.%Y")
        saida = sys.argv[2] if len(sys.argv) > 2 else os.path.join(PASTA, f"Cadastro Terrenos {hoje}_script.kmz")
        gerar(planilha, saida)
        print("Salvo em:", saida)
    except ValueError as e:
        raise SystemExit(str(e))


if __name__ == "__main__":
    main()
