"""
Trava do Coupa entre os aplicativos (Correção de Pedidos e Geração de Pedidos).

Os dois usam o Coupa com o mesmo usuário, cada um no seu Edge. Abertos ao mesmo tempo, um derruba a sessão do
outro ("Unable to read transaction" no Coupa, programa fechando). Quem abre o Coupa grava aqui quem é; o outro
confere antes de abrir e avisa em vez de brigar. Se o programa que travou fechou (até travado), a trava vale nada.
"""
from __future__ import annotations

import ctypes
import json
import os
import sys
from datetime import datetime
from pathlib import Path

ARQUIVO = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "Automacoes" / "coupa_em_uso.json"


def _vivo(pid: int) -> bool:
    if pid == os.getpid():
        return True
    if sys.platform != "win32":
        try:
            os.kill(pid, 0)
            return True
        except OSError:
            return False
    k = ctypes.windll.kernel32
    h = k.OpenProcess(0x1000, False, pid)          # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    codigo = ctypes.c_ulong()
    ok = k.GetExitCodeProcess(h, ctypes.byref(codigo))
    k.CloseHandle(h)
    return bool(ok) and codigo.value == 259         # STILL_ACTIVE


def _edge_aberto(perfil: str) -> bool:
    """O Edge com esse perfil ainda está aberto? (enquanto roda, ele mantém o arquivo 'lockfile' bloqueado)."""
    trava = Path(perfil) / "lockfile"
    if not trava.exists():
        return False
    try:
        with open(trava, "a"):
            return False
    except PermissionError:
        return True
    except OSError:
        return True


def quem_esta_usando(eu: str) -> dict | None:
    """Outro programa (vivo) com o Coupa aberto agora: {"app", "pid", "desde"}; senão None."""
    try:
        dados = json.loads(ARQUIVO.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if dados.get("pid") == os.getpid() or dados.get("app") == eu:
        return None
    try:
        if not _vivo(int(dados.get("pid") or 0)):
            return None
    except (TypeError, ValueError):
        return None
    if dados.get("perfil") and sys.platform == "win32" and not _edge_aberto(dados["perfil"]):
        return None                                  # o programa está aberto, mas o Edge dele já fechou
    return dados


def pegar(eu: str, perfil=None) -> None:
    try:
        ARQUIVO.parent.mkdir(parents=True, exist_ok=True)
        ARQUIVO.write_text(json.dumps({"app": eu, "pid": os.getpid(), "perfil": str(perfil) if perfil else "",
                                       "desde": f"{datetime.now():%d/%m/%Y %H:%M}"}), encoding="utf-8")
    except OSError:
        pass


def soltar(eu: str) -> None:
    try:
        dados = json.loads(ARQUIVO.read_text(encoding="utf-8"))
        if dados.get("pid") == os.getpid() or dados.get("app") == eu:
            ARQUIVO.unlink()
    except (OSError, ValueError):
        pass


def aviso(outro: dict) -> str:
    return (f"O {outro.get('app', 'outro programa')} está com o Coupa aberto (desde {outro.get('desde', '?')}). "
            "Usar os dois ao mesmo tempo derruba a sessão do Coupa de um deles. Espere ele terminar ou feche o "
            "Edge dele, e tente de novo.")
