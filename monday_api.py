"""Leitura do quadro Cadastro de Terrenos do Monday via API, com trava de segurança de cota.

Só LEITURA. Autocontido (só biblioteca padrão + openpyxl), para rodar também dentro do .exe.
Calibração medida em 11/11/2026 (quadro de 11.590 itens):
  - complexidade linear: ~70 por item (só o mapa: ~25); página de 250 itens = melhor ponto (47 chamadas, ~3 min)
  - o painel de consumo (platform_api.daily_analytics) conta 1 chamada por chamada (fator medido ~1,0)
  - o painel atrasa ~15 min; por isso a trava usa fator de segurança 1,5 e uma reserva do limite diário.
Nada daqui vai para o Git: o token fica em arquivo .env local (fora do repositório).
"""
import datetime as dt
import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.request

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

API_URL = "https://api.monday.com/v2"
API_VERSION = "2025-10"
QUADRO_CADASTRO = "18438254737"
CONTA_DIRECIONAL = "direcional-team"  # slug da conta da Direcional no Monday
LIMITE_DIARIO = 25000
RESERVA = 5000          # sempre sobra isso do limite diário para o resto da operação
FATOR_SEGURANCA = 1.5   # medido ~1,0; 1,5 cobre o atraso do painel e chamadas repetidas
PAGINA = 250
CHAMADAS_FIXAS = 4      # metadados + 2 leituras do painel + folga


class ErroMonday(Exception):
    pass


# --------------------------------------------------------------------- token (DPAPI)
PASTA_DADOS = "CadastroTerrenos"
_ENTROPIA_DPAPI = b"direcional-cadastro-terrenos-monday-v1"


def _dpapi_cifrar(dados: bytes) -> bytes:
    """Cifra bytes com a chave do usuário Windows logado nesta máquina (CryptProtectData)."""
    if sys.platform != "win32":
        return dados
    import ctypes
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf_in = ctypes.create_string_buffer(dados, len(dados))
    buf_ent = ctypes.create_string_buffer(_ENTROPIA_DPAPI, len(_ENTROPIA_DPAPI))
    blob_in = DATA_BLOB(len(dados), buf_in)
    blob_ent = DATA_BLOB(len(_ENTROPIA_DPAPI), buf_ent)
    blob_out = DATA_BLOB()
    # CRYPTPROTECT_UI_FORBIDDEN = 0x1
    ok = ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(blob_in), "CadastroTerrenosMonday", ctypes.byref(blob_ent),
        None, None, 0x1, ctypes.byref(blob_out),
    )
    if not ok:
        raise OSError("Falha ao cifrar credencial via Windows DPAPI.")
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)


def _dpapi_decifrar(cifrado: bytes) -> bytes:
    """Decifra bytes protegidos via Windows DPAPI (CryptUnprotectData)."""
    if sys.platform != "win32":
        return cifrado
    import ctypes
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf_in = ctypes.create_string_buffer(cifrado, len(cifrado))
    buf_ent = ctypes.create_string_buffer(_ENTROPIA_DPAPI, len(_ENTROPIA_DPAPI))
    blob_in = DATA_BLOB(len(cifrado), buf_in)
    blob_ent = DATA_BLOB(len(_ENTROPIA_DPAPI), buf_ent)
    blob_out = DATA_BLOB()
    ok = ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(blob_in), None, ctypes.byref(blob_ent),
        None, None, 0x1, ctypes.byref(blob_out),
    )
    if not ok:
        raise ValueError("Credencial DPAPI inválida ou pertencente a outro usuário/máquina.")
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)


def pasta_dados_usuario(appdata=None):
    raiz = appdata or os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(raiz, PASTA_DADOS)


def _arq_token_dpapi(appdata=None):
    return os.path.join(pasta_dados_usuario(appdata), "token.dpapi")


def pastas_do_token(base=None, appdata=None):
    """Caminhos legados (.env) mantidos apenas para leitura/migração transparente."""
    base = base or os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
    raiz = appdata or os.environ.get("APPDATA") or os.path.expanduser("~")
    return [os.path.join(base, ".env"), os.path.join(raiz, "KMZ Cadastro", ".env")]


def _ler_env_legado(caminho):
    if not os.path.isfile(caminho):
        return None
    with open(caminho, encoding="utf-8") as f:
        for linha in f:
            achado = re.match(r"\s*MONDAY_TOKEN\s*=\s*(.+?)\s*$", linha)
            if achado:
                return achado.group(1).strip().strip("\"'")
    return None


def carregar_token(base=None, appdata=None):
    tok = os.environ.get("MONDAY_TOKEN")
    if tok:
        return tok.strip()
    arq_dpapi = _arq_token_dpapi(appdata)
    if os.path.isfile(arq_dpapi):
        try:
            with open(arq_dpapi, "rb") as f:
                texto = _dpapi_decifrar(f.read()).decode("utf-8").strip()
            if texto:
                return texto
        except (OSError, ValueError):
            pass
    env_dev, env_legado = pastas_do_token(base, appdata)
    tok_legado = _ler_env_legado(env_legado)
    if tok_legado:
        salvar_token(tok_legado, appdata=appdata)
        return tok_legado
    return _ler_env_legado(env_dev)


def salvar_token(token, appdata=None):
    """Guarda o token cifrado via DPAPI em %APPDATA%\\CadastroTerrenos\\token.dpapi e apaga .env legado."""
    caminho = _arq_token_dpapi(appdata)
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    cifrado = _dpapi_cifrar(token.strip().encode("utf-8"))
    with open(caminho, "wb") as f:
        f.write(cifrado)
    _, env_legado = pastas_do_token(appdata=appdata)
    if os.path.isfile(env_legado):
        try:
            os.remove(env_legado)
        except OSError:
            pass
    return caminho


def remover_token(appdata=None):
    """Apaga o token salvo neste perfil do Windows (DPAPI e eventual .env legado em %APPDATA%)."""
    for arq in (_arq_token_dpapi(appdata), pastas_do_token(appdata=appdata)[1]):
        if os.path.isfile(arq):
            try:
                os.remove(arq)
            except OSError:
                pass


# -------------------------------------------------------------------- acesso
def conferir_acesso(token, abrir=urllib.request.urlopen):
    """Confere no Monday se o token é de alguém da conta Direcional com acesso ao quadro do Cadastro.

    Cada pessoa usa o próprio token (decisão do Victor, 10/12): quem vê o quadro no Monday usa o programa;
    leitores (viewers) não têm API, e conta desativada derruba o acesso sozinha. 1 chamada leve.
    Devolve {"situacao": "liberado" | "negado" | "sem_rede" | "sem_token", "nome": ..., "motivo": ...}.
    """
    if not token:
        return {"situacao": "sem_token", "nome": "", "motivo": "Nenhum token do Monday salvo neste computador."}
    corpo = json.dumps({"query": "query ($b:[ID!]) { me { name account { slug } } boards(ids:$b) { id } }",
                        "variables": {"b": [QUADRO_CADASTRO]}}).encode()
    cab = {"Authorization": token.strip(), "Content-Type": "application/json", "API-Version": API_VERSION}
    try:
        with abrir(urllib.request.Request(API_URL, data=corpo, headers=cab), timeout=15) as r:
            dados = json.loads(r.read())
    except urllib.error.HTTPError as e:
        if e.code in (401, 403):
            return {"situacao": "negado", "nome": "", "motivo": "O Monday recusou este token (inválido, apagado ou de conta desativada)."}
        return {"situacao": "sem_rede", "nome": "", "motivo": f"O Monday respondeu com erro {e.code}."}
    except (urllib.error.URLError, OSError, ValueError) as e:
        return {"situacao": "sem_rede", "nome": "", "motivo": f"Sem conexão com o Monday ({e})."}
    if dados.get("errors") or "error_message" in dados:
        return {"situacao": "negado", "nome": "", "motivo": "O Monday recusou este token (inválido, apagado ou de conta desativada)."}
    me = (dados.get("data") or {}).get("me") or {}
    nome = me.get("name") or ""
    if (me.get("account") or {}).get("slug") != CONTA_DIRECIONAL:
        return {"situacao": "negado", "nome": nome, "motivo": "Este token não é de uma conta da Direcional no Monday."}
    if not (dados.get("data") or {}).get("boards"):
        return {"situacao": "negado", "nome": nome,
                "motivo": "Este token não tem acesso ao quadro “Oficial - Cadastro de Terrenos”."}
    return {"situacao": "liberado", "nome": nome, "motivo": ""}


# ----------------------------------------------------------------------- API
class Cliente:
    def __init__(self, token, log=print):
        self.token, self.log, self.chamadas = token, log, 0

    def consulta(self, query, variaveis=None, tentativas=4):
        corpo = json.dumps({"query": query, "variables": variaveis or {}}).encode()
        cab = {"Authorization": self.token, "Content-Type": "application/json", "API-Version": API_VERSION}
        for _ in range(tentativas):
            self.chamadas += 1
            req = urllib.request.Request(API_URL, data=corpo, headers=cab)
            try:
                with urllib.request.urlopen(req, timeout=180) as r:
                    dados = json.loads(r.read())
            except urllib.error.HTTPError as e:
                if e.code == 429:
                    self.log("Limite de taxa do Monday; esperando 30 s...")
                    time.sleep(30)
                    continue
                raise ErroMonday(f"HTTP {e.code}: {e.read()[:200]!r}")
            except Exception as e:
                raise ErroMonday(f"Falha de rede: {e}")
            erros = dados.get("errors") or ([{"message": dados["error_message"]}] if "error_message" in dados else None)
            if not erros:
                return dados["data"]
            texto = json.dumps(erros, ensure_ascii=False)
            if "omplexity" in texto or "rate limit" in texto.lower() or "RATE_LIMIT" in texto:
                espera = int((erros[0].get("extensions") or {}).get("retry_in_seconds", 30))
                self.log(f"Limite de taxa do Monday; esperando {espera} s...")
                time.sleep(espera)
                continue
            raise ErroMonday(texto[:400])
        raise ErroMonday("Limite de taxa: tentativas esgotadas")

    def consumo_hoje(self):
        d = self.consulta("query { platform_api { daily_analytics { last_updated by_day { day usage } } } }")
        da = d["platform_api"]["daily_analytics"]
        por_dia = da.get("by_day") or []
        hoje = dt.date.today().isoformat()
        uso = next((x["usage"] for x in por_dia if x["day"] == hoje), 0)
        return uso, da.get("last_updated")

    def metadados(self, board=QUADRO_CADASTRO):
        d = self.consulta("query ($b:[ID!]) { me { name account { slug } } boards(ids:$b) "
                          "{ id name items_count columns { id title type } groups { id title } } }", {"b": [str(board)]})
        if not d.get("boards"):
            raise ErroMonday("Quadro não encontrado (ID errado ou sem acesso).")
        b = d["boards"][0]
        cols = [c for c in b["columns"] if c["type"] != "name"]
        cont = {}
        for c in cols:
            cont[c["title"].strip()] = cont.get(c["title"].strip(), 0) + 1
        for c in cols:
            c["title"] = c["title"].strip()
            c["rotulo"] = f"{c['title']} ({c['type']})" if cont[c["title"]] > 1 else c["title"]
        return {"id": str(b["id"]), "nome": b["name"], "itens": int(b["items_count"] or 0), "colunas": cols,
                "grupos": {g["id"]: g["title"] for g in b["groups"]}, "usuario": d["me"]["name"]}


# --------------------------------------------------------------------- trava
def verificar_trava(cli, itens, pagina=PAGINA):
    """Antes de puxar: lê o consumo do dia, estima as chamadas e decide. Devolve dict com 'ok' e o motivo."""
    uso, atualizado = cli.consumo_hoje()
    chamadas = math.ceil(max(itens, 1) / pagina) + CHAMADAS_FIXAS
    estimado = math.ceil(chamadas * FATOR_SEGURANCA)
    teto = LIMITE_DIARIO - RESERVA
    ok = uso + estimado <= teto
    motivo = (f"Uso hoje {uso:,} + estimativa {estimado:,} ({chamadas} chamadas x {FATOR_SEGURANCA}) "
              f"{'cabe' if ok else 'NÃO cabe'} no teto de {teto:,} (limite {LIMITE_DIARIO:,} - reserva {RESERVA:,}).")
    return {"ok": ok, "uso": uso, "atualizado": atualizado, "chamadas": chamadas, "estimado": estimado,
            "teto": teto, "motivo": motivo}


# ------------------------------------------------------------------- leitura
def _query_pagina(com_cursor, n):
    campos = """cursor items { id name created_at updated_at group { id title }
        column_values { id type text value
          ... on LocationValue { lat lng address }
          ... on MirrorValue { display_value }
          ... on BoardRelationValue { display_value linked_item_ids }
          ... on FormulaValue { display_value }
          ... on LinkValue { url text }
          ... on LongTextValue { text }
          ... on SubtasksValue { display_value } } }"""
    if com_cursor:
        return f"query ($c:String!) {{ next_items_page(limit:{n}, cursor:$c) {{ {campos} }} }}"
    return f"query ($b:[ID!]) {{ boards(ids:$b) {{ items_page(limit:{n}) {{ {campos} }} }} }}"


def puxar(cli, meta, pagina=PAGINA, limite=None, log=print, parar=lambda: False, progresso=None):
    """Lê todos os itens (ou até `limite`) por cursor. Devolve a lista de itens."""
    itens, cursor, primeira = [], None, True
    while primeira or cursor:
        if parar():
            raise ErroMonday("Cancelado pelo usuário.")
        n = min(pagina, limite - len(itens)) if limite else pagina
        if primeira:
            d = cli.consulta(_query_pagina(False, n), {"b": [meta["id"]]})
            pag = d["boards"][0]["items_page"]
        else:
            d = cli.consulta(_query_pagina(True, n), {"c": cursor})
            pag = d["next_items_page"]
        itens.extend(pag.get("items") or [])
        cursor = pag.get("cursor")
        primeira = False
        log(f"Lidos {len(itens):,} de ~{meta['itens']:,} itens")
        if progresso:
            progresso(len(itens), min(meta["itens"], limite) if limite else meta["itens"])
        if limite and len(itens) >= limite:
            break
    return itens


# ------------------------------------------------------- conversão em linhas
def _limpar(v):
    return "" if v is None else ILLEGAL_CHARACTERS_RE.sub("", str(v))


def _numero(t):
    if t is None or str(t).strip() == "":
        return None
    try:
        f = float(str(t).strip().replace(",", "."))
        return int(f) if f.is_integer() else f
    except ValueError:
        return _limpar(t)


def _data(t):
    if not t:
        return None
    try:
        return dt.date.fromisoformat(str(t).strip().split()[0])
    except ValueError:
        return _limpar(t)


def _local(cv):
    lat, lng, end = cv.get("lat"), cv.get("lng"), cv.get("address")
    if (lat is None or lng is None) and cv.get("value"):
        try:
            v = json.loads(cv["value"])
            lat, lng, end = v.get("lat") if lat is None else lat, v.get("lng") if lng is None else lng, end or v.get("address")
        except (ValueError, TypeError):
            pass
    try:
        lat = float(lat) if lat not in (None, "") else None
        lng = float(lng) if lng not in (None, "") else None
    except (ValueError, TypeError):
        lat = lng = None
    return _limpar(end or cv.get("text") or ""), lat, lng


def _celulas(col, cv):
    t, cv = col["type"], cv or {}
    if t == "location":
        return list(_local(cv))
    if t == "board_relation":
        return [_limpar(cv.get("display_value") or cv.get("text")), ", ".join(str(x) for x in cv.get("linked_item_ids") or [])]
    if t in ("mirror", "formula", "subtasks"):
        return [_limpar(cv.get("display_value") or cv.get("text"))]
    if t == "numbers":
        return [_numero(cv.get("text"))]
    if t == "date":
        return [_data(cv.get("text"))]
    if t == "link":
        u, x = _limpar(cv.get("url")), _limpar(cv.get("text"))
        return [f"{x} ({u})" if u and x and u != x else (u or x)]
    return [_limpar(cv.get("text"))]


def cabecalhos(meta):
    cab = ["ID Monday", "Grupo", "Name", "Criado em", "Atualizado em"]
    for c in meta["colunas"]:
        if c["type"] == "location":
            cab += [f"{c['rotulo']} (Texto)", f"{c['rotulo']} - Latitude", f"{c['rotulo']} - Longitude"]
        elif c["type"] == "board_relation":
            cab += [c["rotulo"], f"{c['rotulo']} (IDs Monday)"]
        else:
            cab.append(c["rotulo"])
    return cab


def linhas_completas(meta, itens):
    saida = []
    for it in itens:
        mapa = {cv["id"]: cv for cv in it.get("column_values") or []}
        grupo = (it.get("group") or {}).get("title") or meta["grupos"].get((it.get("group") or {}).get("id"), "")
        linha = [_limpar(it["id"]), _limpar(grupo), _limpar(it["name"]), _limpar(it.get("created_at")), _limpar(it.get("updated_at"))]
        for c in meta["colunas"]:
            linha += _celulas(c, mapa.get(c["id"]))
        saida.append(linha)
    return saida


# ------------------------------------------------- aba no formato do gerador
EMPRESA_POR_REGIONAL = {"DIRE": "Direcional", "RIVA": "Riva", "ABYTA": "Abytá", "ABYTÁ": "Abytá"}


def empresa_da_regional(regional):
    """Regional (DIRE SPC / RIVA SPI / ABYTÁ...) -> Empresa. Vazio se não reconhecer."""
    primeira = (regional or "").strip().upper().split(" ")[0] if regional else ""
    return EMPRESA_POR_REGIONAL.get(primeira, "")


CAB_CADASTRO = ["Nome do Terreno", "Status Direcional", "Município", "Regional", "Empresa", "Endereço", "Área (m²)",
                "Latitude", "Longitude", "Data \nCadastro", "Observação", "RESP. DIRECIONAL"]


def _norm(s):
    import unicodedata
    return " ".join(unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower().split())


def aba_cadastro(meta, cab, linhas):
    """Cruza as colunas do Monday com os campos do KMZ (Saúde -> Status Direcional, Cidade -> Município...).
    Devolve (linhas, avisos). Campos que não existem mais no Monday (Parceiro, Responsável do parceiro) são omitidos."""
    ix = {_norm(c): i for i, c in enumerate(cab)}

    def i_(*nomes):
        for n in nomes:
            if _norm(n) in ix:
                return ix[_norm(n)]
        return None
    mapa = {"Nome do Terreno": i_("Name"), "Status Direcional": i_("Saúde"), "Município": i_("Cidade"),
            "Regional": i_("Regional"), "Endereço": i_("Endereço", "Local (Texto)"), "Área (m²)": i_("Área"),
            "Latitude": i_("Local - Latitude"), "Longitude": i_("Local - Longitude"),
            "Data \nCadastro": i_("Data Cadastro"), "Observação": i_("Comentário Terreno"),
            "RESP. DIRECIONAL": i_("Último Responsável Interno", "Ultimo Responsavel Interno")}
    avisos = [f"Coluna do Monday não encontrada para '{k.strip()}'" for k, v in mapa.items() if v is None]
    saida = []
    for r in linhas:
        v = lambda k: (r[mapa[k]] if mapa[k] is not None else None)
        saida.append([v("Nome do Terreno"), v("Status Direcional"), v("Município"), v("Regional"),
                      empresa_da_regional(v("Regional")), v("Endereço"), v("Área (m²)"), v("Latitude"), v("Longitude"),
                      v("Data \nCadastro"), v("Observação"), v("RESP. DIRECIONAL")])
    return saida, avisos


# -------------------------------------------------------------------- Excel
def salvar_xlsx(caminho, meta, cab, linhas, resumo):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cadastro"
    cad, avisos = aba_cadastro(meta, cab, linhas)
    ws.append(CAB_CADASTRO)
    for r in cad:
        ws.append(r)
    wd = wb.create_sheet("Dados completos")
    wd.append(cab)
    for r in linhas:
        wd.append(r)
    wr = wb.create_sheet("Resumo")
    wr.append(["Campo", "Valor"])
    for k, v in resumo.items():
        wr.append([k, _limpar(v)])
    for a in avisos:
        wr.append(["Aviso", a])
    for w in (ws, wd, wr):
        w.freeze_panes = "A2"
        for c in range(1, w.max_column + 1):
            cel = w.cell(row=1, column=c)
            cel.fill, cel.font = PatternFill("solid", fgColor="1B365D"), Font(color="FFFFFF", bold=True)
            w.column_dimensions[get_column_letter(c)].width = 22
    wb.save(caminho)
    return avisos


# ---------------------------------------------------- fluxo completo (1 clique)
def previa_trava(token, limite=None):
    """Só consulta (2 chamadas): quadro, consumo do dia e decisão da trava. Para mostrar na tela antes de puxar."""
    cli = Cliente(token)
    meta = cli.metadados()
    alvo = min(meta["itens"], limite) if limite else meta["itens"]
    t = verificar_trava(cli, alvo)
    t.update({"itens": meta["itens"], "alvo": alvo, "colunas": len(meta["colunas"]), "quadro": meta["nome"]})
    return t


def puxar_e_salvar(token, caminho_xlsx, limite=None, log=print, forcar=False, parar=lambda: False, progresso=None):
    """Trava -> leitura -> Excel -> medição do consumo. Devolve dict com o resumo."""
    cli = Cliente(token, log)
    meta = cli.metadados()
    alvo = min(meta["itens"], limite) if limite else meta["itens"]
    log(f"Quadro: {meta['nome']} | {meta['itens']:,} itens | {len(meta['colunas'])} colunas")
    t = verificar_trava(cli, alvo)
    log(t["motivo"] + f" (painel atualizado em {t['atualizado']})")
    if not t["ok"] and not forcar:
        raise ErroMonday("Trava de segurança: " + t["motivo"])
    inicio = cli.chamadas
    t0 = time.time()
    itens = puxar(cli, meta, limite=limite, log=log, parar=parar, progresso=progresso)
    cab = cabecalhos(meta)
    linhas = linhas_completas(meta, itens)
    gastas = cli.chamadas - inicio
    depois, atualizado_depois = cli.consumo_hoje()
    com_coord = sum(1 for r in linhas if _tem_coord(cab, r))
    resumo = {"Quadro": f"{meta['nome']} ({meta['id']})", "Exportado em": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
              "Itens esperados": meta["itens"], "Itens lidos": len(linhas), "Com coordenada": com_coord,
              "Sem coordenada": len(linhas) - com_coord, "Chamadas de leitura": gastas,
              "Painel antes": t["uso"], "Painel depois (atraso ~15 min)": depois, "Segundos": round(time.time() - t0)}
    avisos = salvar_xlsx(caminho_xlsx, meta, cab, linhas, resumo)
    log(f"Consumo: painel {t['uso']:,} -> {depois:,} (o painel atrasa ~15 min); chamadas feitas: {cli.chamadas}")
    return {"itens": len(linhas), "com_coord": com_coord, "chamadas": cli.chamadas, "uso_antes": t["uso"],
            "uso_depois": depois, "avisos": avisos, "xlsx": caminho_xlsx}


def _tem_coord(cab, r):
    try:
        i, j = cab.index(next(c for c in cab if c.endswith("Latitude"))), cab.index(next(c for c in cab if c.endswith("Longitude")))
    except StopIteration:
        return False
    return r[i] is not None and r[j] is not None


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Puxa o Cadastro do Monday (com trava) e salva em Excel.")
    ap.add_argument("saida", help="caminho do .xlsx de saída")
    ap.add_argument("--limite", type=int, default=None, help="só N itens (teste)")
    ap.add_argument("--forcar", action="store_true")
    a = ap.parse_args()
    tok = carregar_token() or sys.exit("Token não encontrado (MONDAY_TOKEN no ambiente ou arquivo .env).")
    try:
        print(puxar_e_salvar(tok, a.saida, a.limite, forcar=a.forcar))
    except ErroMonday as e:
        sys.exit(f"ERRO: {e}")
