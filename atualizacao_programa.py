"""Atualização do programa pelo GitHub: baixa sozinho, confere o carimbo e troca quando o usuário deixar.

O repositório publica ``versao.json`` (raiz, branch main)::

    {"versao", "url", "sha256", "notas", "versao_minima", "motivo_minima", "assinatura"}

- ``assinatura``: carimbo Ed25519 do autor sobre o resto do manifesto. A chave secreta fica só no PC de quem
  publica; aqui vai a pública. Manifesto sem carimbo válido é recusado (nem baixa, nem bloqueia ninguém).
- ``sha256``: código do zip; o arquivo baixado só é usado se bater.
- ``versao_minima``: versão abaixo dela tem erro crítico; o programa trava até atualizar.
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import sys
import time
import urllib.request
import zipfile
from pathlib import Path
from typing import Any, Callable

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

from versao import VERSAO

REPOSITORIO = "direcional-victorcunha/cadastro-terrenos-kmz"
URL_MANIFESTO = f"https://raw.githubusercontent.com/{REPOSITORIO}/main/versao.json"
URL_PAGINA = f"https://github.com/{REPOSITORIO}/releases/latest"
PREFIXO_DOWNLOAD = f"https://github.com/{REPOSITORIO}/releases/download/"
CHAVE_PUBLICA_HEX = "357197622ec0b6a1a672d4d4268c88b704cd78395b988678abacead1abc1c1dc"
PASTA_APP = "Cadastro Terrenos"
EXECUTAVEL = "Cadastro Terrenos.exe"
ESPERA_ABRIR_S = 90
_PAUSA_2S = "ping -n 3 127.0.0.1 >nul"
TEMPO_REDE_S = 5


def empacotado() -> bool:
    return bool(getattr(sys, "frozen", False))


def _numeros(versao: str) -> tuple[int, ...]:
    return tuple(int(p) for p in versao.strip().lstrip("v").split("."))


def e_mais_nova(candidata: str, atual: str = VERSAO) -> bool:
    try:
        return _numeros(candidata) > _numeros(atual)
    except ValueError:
        return False


def conteudo_assinado(manifesto: dict[str, Any]) -> bytes:
    """Bytes que o carimbo cobre: o manifesto sem a assinatura, em forma canônica."""
    resto = {k: v for k, v in manifesto.items() if k != "assinatura"}
    return json.dumps(resto, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode("utf-8")


def assinatura_confere(manifesto: dict[str, Any], chave_publica_hex: str = CHAVE_PUBLICA_HEX) -> bool:
    try:
        chave = Ed25519PublicKey.from_public_bytes(bytes.fromhex(chave_publica_hex))
        chave.verify(bytes.fromhex(str(manifesto.get("assinatura", ""))), conteudo_assinado(manifesto))
    except (InvalidSignature, ValueError):
        return False
    return str(manifesto.get("url", "")).startswith(PREFIXO_DOWNLOAD)


def _baixar_json(url: str) -> dict[str, Any]:
    with urllib.request.urlopen(url, timeout=TEMPO_REDE_S) as resp:  # noqa: S310 (https fixo do repositório)
        return json.loads(resp.read().decode("utf-8"))


def verificar(
    buscar: Callable[[str], dict[str, Any]] = _baixar_json,
    forcar: bool = False,
    chave_publica_hex: str = CHAVE_PUBLICA_HEX,
) -> dict[str, Any] | None:
    """O que o GitHub tem de novo, ou None (nada novo, sem internet ou PC de desenvolvimento)."""
    if not empacotado() and not forcar:
        return None
    try:
        manifesto = buscar(URL_MANIFESTO)
        versao = str(manifesto["versao"])
    except (OSError, ValueError, KeyError, TypeError):
        return None
    if not e_mais_nova(versao):
        return None
    confere = assinatura_confere(manifesto, chave_publica_hex)
    minima = str(manifesto.get("versao_minima") or "")
    return {
        "versao": versao,
        "notas": str(manifesto.get("notas", "")),
        "confere": confere,
        "critica": confere and bool(minima) and e_mais_nova(minima),
        "motivo": str(manifesto.get("motivo_minima", "")) if confere else "",
        "url": str(manifesto.get("url", "")),
        "sha256": str(manifesto.get("sha256", "")).lower(),
        "pode_trocar": pode_trocar(),
        "pagina": URL_PAGINA,
    }


def pasta_instalacao() -> Path:
    return Path(sys.executable).resolve().parent if empacotado() else Path(__file__).resolve().parent


def pode_trocar() -> bool:
    return empacotado() and os.access(pasta_instalacao(), os.W_OK)


def pasta_atualizacao() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    return base / "CadastroTerrenos" / "atualizacao"


def _sha256(arquivo: Path) -> str:
    h = hashlib.sha256()
    with arquivo.open("rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return h.hexdigest()


def _baixar_arquivo(url: str, destino: Path, progresso: Callable[[float], None]) -> None:
    with urllib.request.urlopen(url, timeout=30) as resp, destino.open("wb") as f:  # noqa: S310
        total = int(resp.headers.get("Content-Length") or 0)
        lido = 0
        for bloco in iter(lambda: resp.read(1 << 20), b""):
            f.write(bloco)
            lido += len(bloco)
            if total:
                progresso(lido / total)


def baixar(
    info: dict[str, Any],
    base: Path | None = None,
    progresso: Callable[[float], None] = lambda p: None,
    baixar_arquivo: Callable[[str, Path, Callable[[float], None]], None] = _baixar_arquivo,
) -> Path:
    """Baixa o zip, confere o SHA-256, extrai e marca como pronta. Devolve a pasta nova."""
    if not info.get("confere"):
        raise ValueError("A versão nova não tem o carimbo do autor; não vou baixar.")
    base = base or pasta_atualizacao()
    if versao_que_falhou(base) == info["versao"]:
        raise ValueError(f"A versão {info['versao']} não abriu neste computador e foi desfeita; aguarde a próxima.")
    pasta = base / info["versao"]
    nova = pasta / PASTA_APP
    if (pasta / "pronta").exists() and (nova / EXECUTAVEL).exists():
        return nova
    if pasta.exists():
        shutil.rmtree(pasta)
    pasta.mkdir(parents=True)
    zip_local = pasta / "novo.zip"
    baixar_arquivo(info["url"], zip_local, progresso)
    if _sha256(zip_local) != info["sha256"]:
        shutil.rmtree(pasta)
        raise ValueError("O arquivo baixado não confere com o publicado (download corrompido ou trocado).")
    invalido = False
    with zipfile.ZipFile(zip_local) as z:
        raiz_destino = pasta.resolve()
        for membro in z.namelist():
            alvo = (raiz_destino / membro).resolve()
            if not alvo.is_relative_to(raiz_destino):
                invalido = True
                break
        if not invalido:
            z.extractall(pasta)
    if invalido:
        shutil.rmtree(pasta)
        raise ValueError("Pacote de atualização inválido (caminho fora do destino).")
    zip_local.unlink()
    if not (nova / EXECUTAVEL).exists():
        shutil.rmtree(pasta)
        raise ValueError("O arquivo baixado não é um Cadastro Terrenos válido.")
    (pasta / "notas.txt").write_text(info.get("notas") or "", encoding="utf-8")
    (pasta / "pronta").write_text(info["versao"], encoding="utf-8")
    return nova


def versao_que_falhou(base: Path | None = None) -> str:
    arq = (base or pasta_atualizacao()) / "falhou"
    return arq.read_text(encoding="ascii").strip() if arq.exists() else ""


def pendente(base: Path | None = None) -> Path | None:
    """Pasta da versão mais nova já baixada e conferida, se for mais nova que esta."""
    base = base or pasta_atualizacao()
    if not base.exists():
        return None
    prontas = [
        p for p in base.iterdir()
        if p.is_dir() and (p / "pronta").exists() and (p / PASTA_APP / EXECUTAVEL).exists() and e_mais_nova(p.name)
        and p.name != versao_que_falhou(base)  # versão desfeita nunca é tentada de novo
    ]
    if not prontas:
        return None
    return max(prontas, key=lambda p: _numeros(p.name)) / PASTA_APP


def trocando_agora(base: Path | None = None, validade_s: int = 180) -> bool:
    trava = (base or pasta_atualizacao()) / "trocando"
    if not trava.exists() or time.time() - trava.stat().st_mtime >= validade_s:
        return False
    # A trava nomeia a versão que está sendo instalada: se é esta, foi o script que me abriu.
    return trava.read_text(encoding="utf-8").strip() != VERSAO


def marcar_que_abriu(base: Path | None = None) -> str:
    """Avisa o script da troca que esta versão abriu. Devolve a versão que tinha aberto antes ("" se nenhuma)."""
    base = base or pasta_atualizacao()
    base.mkdir(parents=True, exist_ok=True)
    ok = base / "abriu.ok"
    antes = ok.read_text(encoding="utf-8").strip() if ok.exists() else ""
    ok.write_text(VERSAO, encoding="utf-8")
    return antes


def aplicar(
    nova: Path,
    instalacao: Path | None = None,
    executavel: str = EXECUTAVEL,
    espera_s: int = ESPERA_ABRIR_S,
) -> Path:
    """Escreve o script que espera o programa fechar, guarda a versão atual, copia a nova e abre."""
    instalacao = instalacao or pasta_instalacao()
    base = nova.parent.parent
    anterior, ok, trava = base / "anterior", base / "abriu.ok", base / "trocando"
    trava.write_text(nova.parent.name, encoding="utf-8")
    copiar = "/NFL /NDL /NJH /NJS /NP >nul"
    voltas = max(1, espera_s // 2)
    bat = base / "trocar.bat"
    bat.write_text(
        "\r\n".join(
            [
                "@echo off",
                "chcp 65001 >nul",
                _PAUSA_2S,
                ":esperar",
                f'tasklist /FI "IMAGENAME eq {executavel}" 2>nul | find /I "{executavel}" >nul',
                "if not errorlevel 1 (ping -n 2 127.0.0.1 >nul & goto esperar)",
                f'if exist "{anterior}" rmdir /s /q "{anterior}"',
                f'robocopy "{instalacao}" "{anterior}" /MIR {copiar}',
                f'robocopy "{nova}" "{instalacao}" /MIR {copiar}',
                # Sem a trava antes de abrir: a versão aberta (nova ou anterior) não pode achar que há troca em curso.
                f'if exist "{trava}" del "{trava}"',
                f'if exist "{ok}" del "{ok}"',
                f'start "" /B "{instalacao}\\{executavel}"',
                "set /a n=0",
                ":conferir",
                _PAUSA_2S,
                f'if exist "{ok}" goto fim',
                "set /a n+=1",
                f"if %n% lss {voltas} goto conferir",
                f'taskkill /F /IM "{executavel}" >nul 2>&1',
                _PAUSA_2S,
                f'robocopy "{anterior}" "{instalacao}" /MIR {copiar}',
                f'>"{base / "falhou"}" echo {nova.parent.name}',
                f'rmdir /s /q "{nova.parent}"',  # antes de reabrir: a anterior não pode achá-la pendente
                f'start "" /B "{instalacao}\\{executavel}"',
                ":fim",
                f'if exist "{nova.parent}" rmdir /s /q "{nova.parent}"',
                f'if exist "{anterior}" rmdir /s /q "{anterior}"',
                f'if exist "{trava}" del "{trava}"',
                "cd /d %TEMP%",
                '(goto) 2>nul & del "%~f0"',
                "",
            ]
        ),
        encoding="utf-8",
    )
    return bat


def iniciar_troca(bat: Path) -> None:
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    subprocess.Popen(["cmd", "/c", str(bat)], creationflags=flags, close_fds=True)  # noqa: S603,S607


def pronta_para_instalar(base: Path | None = None) -> tuple[Path, str, str] | None:
    """Versão nova já baixada e conferida: (pasta, versão, o que mudou). Nunca instala sozinha: quem decide é a pessoa."""
    if not pode_trocar():
        return None
    nova = pendente(base)
    if nova is None:
        return None
    notas = nova.parent / "notas.txt"
    return nova, nova.parent.name, notas.read_text(encoding="utf-8").strip() if notas.exists() else ""


def instalar(nova: Path) -> None:
    """Dispara a troca (o programa deve fechar logo em seguida; o script reabre a versão nova)."""
    iniciar_troca(aplicar(nova))
