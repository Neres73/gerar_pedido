"""
Geração de Pedidos no Coupa — interface gráfica.

Usa o main.py como "motor": esta tela escolhe a nota (ou a planilha) e o perfil do
cabeçalho, chama as mesmas funções e mostra o andamento em linguagem simples.
As perguntas que o main.py fazia com input() viram janelas.

O Coupa roda numa thread só (o Playwright exige isso), que fica viva enquanto o
aplicativo estiver aberto: o Edge continua aberto e logado de uma nota para a outra.
"""
import builtins
import ctypes
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk

PASTA_APP = Path(__file__).resolve().parent
INSTALADO = (PASTA_APP.parent / "python").is_dir()          # programa instalado (python ao lado de app)
PASTA_DADOS = PASTA_APP.parent if INSTALADO else PASTA_APP   # fora de /app: sobrevive às atualizações
ARQUIVO_CONFIG = PASTA_DADOS / "config.json"
ICONE = PASTA_APP / "icone.ico"
sys.path.insert(0, str(PASTA_APP))


# =====================================================================
#      PONTE ENTRE O MOTOR (thread do Coupa) E A TELA (thread principal)
# =====================================================================
fila_ui = queue.Queue()
_trava = threading.Lock()
_contexto = []                    # linhas impressas pelo motor desde a última pergunta
_silencio = threading.local()     # enquanto ativo, o que é impresso não entra no contexto
ESTADO_TEXTO = {"item": ""}       # último "── Item n/N ──" impresso (as perguntas de PLU usam)
RE_ITEM = re.compile(r"── Item (\d+)/(\d+) ──")


class EscritorFila:
    """Substitui o print(): tudo que o motor imprime chega na tela e fica guardado como
    contexto da próxima pergunta (o que o terminal mostrava logo acima do input)."""
    def __init__(self):
        self.resto = ""

    def write(self, texto):
        if not texto:
            return 0
        texto = str(texto)
        fila_ui.put(("log", texto))
        if not getattr(_silencio, "ativo", False):
            with _trava:
                partes = (self.resto + texto).split("\n")
                self.resto = partes.pop()
                for linha in partes:
                    _contexto.append(linha)
                    if RE_ITEM.search(linha):
                        ESTADO_TEXTO["item"] = linha.strip()
                del _contexto[:-80]
        return len(texto)

    def flush(self):
        pass


ESCRITOR = EscritorFila()


def _pegar_contexto():
    with _trava:
        linhas = list(_contexto)
        if ESCRITOR.resto.strip():
            linhas.append(ESCRITOR.resto)
        _contexto.clear()
        ESCRITOR.resto = ""
    return linhas


def input_pela_tela(prompt=""):
    """Substitui o input(): mostra a pergunta numa janela e espera a resposta.
    Fechar a janela (ou clicar em Parar) para a automação com segurança - o progresso fica salvo."""
    if threading.current_thread() is threading.main_thread():
        return ""
    contexto = _pegar_contexto()
    _silencio.ativo = True
    try:
        sys.stdout.write(str(prompt))       # vai para o log (tela e arquivo), não para o contexto
    finally:
        _silencio.ativo = False
    pedido = {"prompt": str(prompt), "contexto": contexto, "item": ESTADO_TEXTO["item"],
              "evento": threading.Event(), "resposta": None}
    fila_ui.put(("input", pedido))
    while not pedido["evento"].wait(0.2):
        pass
    if pedido["resposta"] is None:
        fila_ui.put(("log", "(parado na janela)\n"))
        raise KeyboardInterrupt("parado pela janela")
    fila_ui.put(("log", f"{pedido['resposta'] or '[Enter]'}\n"))
    return pedido["resposta"]


sys.stdout = ESCRITOR
sys.stderr = ESCRITOR
builtins.input = input_pela_tela

# Antes de carregar o motor: se houver versão nova na pasta da rede, atualiza e reabre.
try:
    import atualizador   # noqa: E402
    atualizador.verificar(__file__)
    VERSAO = atualizador.versao_instalada(__file__)
except Exception:
    VERSAO = ""

# Padrões do .env: o da pessoa (fora de /app) tem prioridade sobre o que vem com o programa.
# Carregados aqui, pelo caminho, para não depender da pasta de onde o programa foi aberto.
try:
    from dotenv import load_dotenv
    load_dotenv(PASTA_DADOS / ".env")
    load_dotenv(PASTA_APP / ".env")
except ImportError:
    pass

import main as nucleo                     # noqa: E402  (o motor da automação)
from openpyxl import load_workbook        # noqa: E402


# =====================================================================
#              ESCOLHAS DA TELA QUE O MOTOR PASSA A USAR
# =====================================================================
ESCOLHAS = {}                         # nota, modo e perfil da execução atual
CONFERENCIA = {"divergencias": None}
SEM_PERFIL = "Preencher à mão no Coupa"


def _nota_da_tela():
    """No terminal a nota era colada; aqui ela já foi escolhida na tela (caminho ou texto)."""
    return ESCOLHAS.get("nota", "")


def _perfil_da_tela():
    nome = ESCOLHAS.get("perfil")
    if nome and nome in nucleo.PERFIS:
        return nome, nucleo.PERFIS[nome]
    return None, None


def avisar_etapa(nome, funcao):
    """Embrulha uma etapa do motor para a tela saber quando ela começa."""
    def embrulho(*args, **kwargs):
        fila_ui.put(("etapa", nome))
        return funcao(*args, **kwargs)
    return embrulho


def _guardar_conferencia(funcao):
    def embrulho(*args, **kwargs):
        fila_ui.put(("etapa", "conferencia"))
        divergencias = funcao(*args, **kwargs)
        CONFERENCIA["divergencias"] = len(divergencias or [])
        return divergencias
    return embrulho


nucleo.obter_texto_nota = _nota_da_tela
nucleo.escolher_perfil = _perfil_da_tela
for _funcao, _etapa in (("ler_nota_completa", "nota"), ("ler_planilha", "nota"),
                        ("montar_linhas_da_nota", "plu"), ("verificar_planilha", "plu"),
                        ("lancar_no_coupa", "coupa")):
    setattr(nucleo, _funcao, avisar_etapa(_etapa, getattr(nucleo, _funcao)))
nucleo.conferir_requisicao = _guardar_conferencia(nucleo.conferir_requisicao)


# =====================================================================
#                         CONFIGURAÇÃO SALVA
# =====================================================================
# chave no config.json -> constante do main.py (o padrão vem do .env, se existir)
CAMPOS_MOTOR = {
    "planilha": "CAMINHO_PLANILHA",
    "regioes": "CAMINHO_REGIOES",
    "perfis_json": "PERFIS_JSON",
    "url_coupa": "URL_COUPA",
    "cod_empresa": "COD_EMPRESA",
    "cnpj_raiz": "CNPJ_RAIZ_EMPRESA",
    "cc_exigido": "CC_EXIGIDO",
    "plu_generico": "PLU_GENERICO",
}
PADROES = {chave: str(getattr(nucleo, nome, "") or "") for chave, nome in CAMPOS_MOTOR.items()}
PADRAO_VERIFICAR = bool(nucleo.VERIFICAR_NO_COUPA)


def carregar_config():
    try:
        return json.loads(ARQUIVO_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return {}


def salvar_config(dados):
    try:
        ARQUIVO_CONFIG.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _resolver(caminho):
    """Caminho relativo (ex.: 'perfis.json') procura ao lado do programa."""
    if not caminho or os.path.isabs(caminho):
        return caminho
    for base in (PASTA_DADOS, PASTA_APP):
        if (base / caminho).exists():
            return str(base / caminho)
    return str(PASTA_DADOS / caminho)


def valor_config(cfg, chave):
    return (str(cfg.get(chave) or "").strip() or PADROES.get(chave, "")).strip()


def aplicar_no_motor(cfg):
    """Passa para o main.py o que está salvo nas Configurações."""
    perfis_antes = nucleo.PERFIS_JSON
    for chave, nome in CAMPOS_MOTOR.items():
        valor = valor_config(cfg, chave)
        if chave in ("planilha", "regioes", "perfis_json"):
            valor = _resolver(valor)
        if nome == "PLU_GENERICO":
            valor = valor or None
        setattr(nucleo, nome, valor)
    nucleo.VERIFICAR_NO_COUPA = bool(cfg.get("verificar_no_coupa", PADRAO_VERIFICAR))
    if not os.path.isabs(nucleo.PERFIL_EDGE):      # sessão do Edge num lugar fixo, ao lado do programa
        nucleo.PERFIL_EDGE = str(PASTA_DADOS / Path(nucleo.PERFIL_EDGE).name)
    if nucleo.PERFIS_JSON != perfis_antes or not nucleo.PERFIS:
        nucleo.PERFIS = nucleo._carregar_perfis()


def falta_configurar():
    faltam = []
    if not nucleo.URL_COUPA:
        faltam.append("o endereço do Coupa")
    if not nucleo.COD_EMPRESA:
        faltam.append("o código da empresa")
    if not (nucleo.CAMINHO_PLANILHA and Path(nucleo.CAMINHO_PLANILHA).is_file()):
        faltam.append("a planilha da macro")
    return faltam


# =====================================================================
#              PERGUNTA DO MOTOR -> COMO A JANELA APARECE
# =====================================================================
RE_OPCAO = re.compile(r"\[([^\]]+)\]\s*([^|\[]*)")
RE_OPCAO_LISTA = re.compile(r"^\s*\[(\d+)\]\s+(.+)$")


def _limpar(texto):
    return " ".join(str(texto).split())


def _depois_de(linhas, marcador):
    """As linhas a partir da última que contém o marcador."""
    for k in range(len(linhas) - 1, -1, -1):
        if marcador in linhas[k]:
            return linhas[k:]
    return linhas


def _opcoes_do_prompt(prompt):
    """'[s] sim | [n] próximo | [p] pular item' -> [('s', 'Sim'), ('n', 'Próximo'), ('p', 'Pular item')].
    [Enter] vira resposta vazia."""
    opcoes = []
    for chave, rotulo in RE_OPCAO.findall(prompt):
        chave = chave.strip()
        rotulo = rotulo.strip(" :.").strip()
        if chave.lower() == "enter":
            chave = ""
        if not rotulo:
            continue
        opcoes.append((chave.lower(), rotulo[:1].upper() + rotulo[1:]))
    return opcoes


def interpretar_pergunta(prompt, contexto=(), item_atual=""):
    """Transforma o texto de um input() do main.py na descrição de uma janela:
    título, texto, linhas de detalhe, botões (resposta, rótulo, estilo) e campo de texto."""
    p = _limpar(prompt)
    baixo = p.lower()
    linhas = [l.rstrip() for l in contexto if l.strip()]
    spec = {"titulo": "Responder", "texto": p, "item": "", "detalhes": linhas[-14:], "opcoes": [],
            "lista": [], "campo": False, "dica_campo": "", "valor_campo": "", "campo_obrigatorio": False,
            "cancelavel": True}

    def opcao_campo(rotulo="Confirmar"):
        return ("__campo__", rotulo, "primario")

    # ---- PLU sugerido (verificado ou não no Coupa)
    if "pode ser utilizado" in baixo:
        spec["titulo"] = "Esse PLU pode ser usado?"
        spec["item"] = item_atual.strip("─ ").strip()
        plu = [l for l in linhas if "PLU " in l and ("🔎" in l or "Sugestão" in l)]
        aviso = [l.strip() for l in linhas if l.strip().startswith("⚠")]
        spec["texto"] = _limpar(plu[-1].replace("🔎", "")) if plu else "Confira o PLU no Coupa."
        if aviso:
            spec["texto"] += "\n" + aviso[-1]
        spec["detalhes"] = []
        rotulos = {"s": ("Usar este PLU", "primario"), "n": ("Próxima sugestão", "secundario"),
                   "p": ("Pular item", "texto")}
        for chave, rotulo in _opcoes_do_prompt(p):
            if chave == "número":
                spec["campo"] = True
                spec["dica_campo"] = "Ou digite outro PLU:"
            elif chave in rotulos:
                spec["opcoes"].append((chave, *rotulos[chave]))
        return spec

    if "digite um plu" in baixo or "digite o plu" in baixo:
        spec["titulo"] = "Nenhuma sugestão serviu" if "nenhuma" in baixo else "Sem mais sugestões"
        spec["item"] = item_atual.strip("─ ").strip()
        spec["texto"] = "Digite o PLU para este item, ou pule o item."
        spec["campo"], spec["campo_obrigatorio"] = True, True
        spec["dica_campo"] = "PLU:"
        spec["opcoes"] = [opcao_campo("Usar este PLU"), ("p", "Pular item", "texto")]
        return spec

    # ---- sim / não
    if "[s/n]" in baixo:
        pergunta = _limpar(re.sub(r"\[s/n\]\s*:?", "", p))
        if baixo.startswith("confirma?"):
            spec["titulo"] = "Confira antes de lançar"
            spec["texto"] = "Estas linhas vão para o Coupa."
            spec["detalhes"] = _depois_de(linhas, "Resumo do que será lançado")[1:]
            spec["opcoes"] = [("s", "Lançar no Coupa", "primario"), ("n", "Cancelar", "texto")]
        elif "lançar mesmo assim" in baixo:
            spec["titulo"] = "Há problemas nas linhas"
            spec["texto"] = "A conferência encontrou os problemas abaixo antes de lançar."
            spec["opcoes"] = [("n", "Não lançar", "primario"), ("s", "Lançar mesmo assim", "perigo")]
        elif "usar mesmo assim" in baixo:
            spec["titulo"] = "PLU reprovado no Coupa"
            spec["texto"] = next((l.strip() for l in reversed(linhas) if "Reprovado" in l),
                                 "O Coupa reprovou esse PLU.")
            spec["detalhes"] = []
            spec["opcoes"] = [("n", "Escolher outro", "primario"), ("s", "Usar mesmo assim", "perigo")]
        elif "continuar mesmo assim" in baixo:
            spec["titulo"] = "A soma dos itens não bate"
            spec["texto"] = "Algum item da nota pode não ter sido lido certo."
            spec["opcoes"] = [("n", "Cancelar a nota", "primario"), ("s", "Continuar mesmo assim", "perigo")]
        else:
            spec["texto"] = pergunta
            spec["opcoes"] = [("s", "Sim", "primario"), ("n", "Não", "secundario")]
        return spec

    # ---- confirmação de fornecedor e loja da nota
    if "informações estão corretas" in baixo:
        spec["titulo"] = "Confira a nota"
        spec["texto"] = "Itens, fornecedor e loja que eu li na nota."
        spec["detalhes"] = linhas[-22:]
        estilos = {"s": "primario", "f": "secundario", "l": "secundario", "c": "texto"}
        nomes = {"s": "Está certo", "f": "Corrigir fornecedor", "l": "Corrigir loja", "c": "Cancelar a nota"}
        spec["opcoes"] = [(k, nomes.get(k, r), estilos.get(k, "secundario")) for k, r in _opcoes_do_prompt(p)]
        return spec

    # ---- loja com mais de um centro de custo
    if "qual deles" in baixo:
        spec["titulo"] = "Qual centro de custo?"
        spec["texto"] = next((_limpar(l) for l in linhas if "centro(s) de custo" in l),
                             "Esse CNPJ tem mais de um centro de custo.")
        spec["lista"] = [(m[1], _limpar(m[2])) for m in map(RE_OPCAO_LISTA.match, linhas) if m]
        spec["detalhes"] = [l for l in linhas if "⚠" in l]
        if not spec["lista"]:
            spec["campo"], spec["campo_obrigatorio"] = True, True
            spec["opcoes"] = [opcao_campo()]
        return spec

    # ---- CNPJ digitado
    if baixo.startswith("cnpj d"):
        spec["titulo"] = "CNPJ da loja" if "loja" in baixo else "CNPJ do fornecedor"
        spec["texto"] = ("Destinatário da nota." if "loja" in baixo else "Emitente da nota.")
        spec["detalhes"] = [l for l in linhas if "✖" in l][-2:]
        spec["campo"], spec["campo_obrigatorio"] = True, True
        spec["dica_campo"] = "Só os números, ou com pontos e barra:"
        spec["opcoes"] = [opcao_campo()]
        return spec

    # ---- valor sugerido que dá para manter ou trocar
    if "enter confirma ou digite" in baixo:
        if "valor total do serviço" in baixo:
            spec["titulo"] = "Valor do serviço"
            m = re.search(r"R\$\s*([\d.,]+)", p)
        elif "conta" in baixo:
            spec["titulo"] = "Número da conta"
            m = re.search(r"coluna G da planilha:\s*(.+?)\.\s*Enter", p)
        else:
            spec["titulo"] = "Texto do campo TR"
            m = re.search(r"\(coluna H\):\s*(.+?)\.\s*Enter", p)
        sugestao = m[1].strip() if m else ""
        spec["valor_campo"] = "" if sugestao in ("(vazio)", "?") else sugestao
        spec["texto"] = ("Confira o valor que eu li na nota." if "serviço" in baixo
                         else "Vem da coluna G da planilha." if "conta" in baixo
                         else "Vem da coluna H da planilha e vai em todas as linhas.")
        spec["detalhes"] = [] if "serviço" not in baixo else linhas[-6:]
        spec["campo"] = True
        spec["dica_campo"] = "Confira e corrija se precisar:"
        spec["opcoes"] = [opcao_campo()]
        return spec

    if baixo.startswith("digite") or "a coluna g da planilha está vazia" in baixo:
        spec["titulo"] = "Valor do serviço" if "serviço" in baixo else "Número da conta"
        spec["texto"] = _limpar(p.rstrip(": "))
        spec["campo"], spec["campo_obrigatorio"] = True, True
        spec["opcoes"] = [opcao_campo()]
        return spec

    # ---- perguntas com opções [x] (erro na linha, apagar linhas antigas, ...)
    opcoes = _opcoes_do_prompt(p)
    if opcoes:
        texto = _limpar(p[:p.find("[")]) or p
        if "corrija/cancele a linha" in baixo:
            spec["titulo"] = "Erro ao lançar a linha"
            spec["texto"] = "Corrija ou cancele a linha no Coupa e escolha o que fazer."
            spec["detalhes"] = linhas[-6:]
            nomes = {"": ("Tentar de novo", "primario"), "p": ("Pular a linha", "secundario"),
                     "s": ("Parar (o progresso fica salvo)", "texto")}
        elif "apagar as linhas" in baixo:
            spec["titulo"] = "Apagar as linhas antigas?"
            spec["texto"] = "O carrinho já tem linhas de outra tentativa."
            nomes = {"": ("Apagar", "primario"), "n": ("Manter", "secundario")}
        else:
            spec["texto"] = texto
            nomes = {}
        spec["opcoes"] = [(k, *nomes.get(k, (r, "primario" if i == 0 else "secundario")))
                          for i, (k, r) in enumerate(opcoes)]
        return spec

    # ---- "faça X e aperte Enter"
    if re.search(r"(?:aperte|pressione) enter", baixo):
        spec["opcoes"] = [("", "Continuar", "primario")]
        texto = _limpar(re.split(r"(?:,|;|\.)?\s*(?:e |depois )?(?:aperte|pressione) Enter", p, flags=re.I)[0])
        spec["texto"] = texto.lstrip("⚠ ").strip()
        spec["detalhes"] = []
        if "login" in baixo:
            spec["titulo"] = "Faça o login no Coupa"
            spec["texto"] = ("Entre com a sua conta Microsoft na janela do Edge que abriu. "
                             "Quando a página inicial do Coupa aparecer, clique em Continuar.")
        elif "preencha o cabeçalho" in baixo:
            spec["titulo"] = "Preencha o cabeçalho"
            spec["texto"] = "Preencha o cabeçalho da requisição no Coupa e clique em Continuar para lançar as linhas."
        elif "confira o cabeçalho" in baixo:
            spec["titulo"] = "Confira o cabeçalho"
            spec["texto"] = "Confira o cabeçalho no Coupa e clique em Continuar para lançar as linhas."
            spec["detalhes"] = linhas[-8:]
        elif "corrija as divergências" in baixo:
            spec["titulo"] = "A conferência achou divergências"
            spec["texto"] = "Corrija no Coupa, revise e submeta a requisição. Depois clique em Continuar."
            spec["detalhes"] = _depois_de(linhas, "Conferindo a requisição")[1:]
        elif "submeta a requisição" in baixo:
            spec["titulo"] = "Revise e submeta"
            spec["texto"] = "Tudo bateu com a nota. Revise e submeta a requisição no Coupa; depois clique em Continuar."
            spec["detalhes"] = _depois_de(linhas, "Conferindo a requisição")[1:]
        elif "requisição anterior" in baixo:
            spec["titulo"] = "A requisição anterior ainda está no carrinho"
            spec["texto"] = texto.replace("⚠", "").strip() + ". Depois clique em Continuar."
        elif "ajuste à mão" in baixo:
            spec["titulo"] = "Ajuste a conta à mão"
            spec["texto"] = texto + ". Depois clique em Continuar."
            spec["detalhes"] = linhas[-3:]
        elif "planilha está aberta" in baixo:
            spec["titulo"] = "Feche a planilha"
            spec["texto"] = ("A planilha da macro está aberta no Excel. Feche-a para eu gravar o que aprendi "
                             "e clique em Continuar.")
            spec["cancelavel"] = False
        else:
            spec["titulo"] = "Continuar?"
        return spec

    # ---- qualquer outra pergunta
    spec["campo"] = True
    spec["opcoes"] = [opcao_campo("OK")]
    return spec


# =====================================================================
#                 O MOTOR: UMA THREAD SÓ PARA O COUPA
# =====================================================================
class Motor:
    """Recebe pedidos da tela e executa uma requisição por vez. O Playwright fica sempre na
    mesma thread, e o Edge continua aberto (e logado) de uma nota para a outra."""

    def __init__(self):
        self.pedidos = queue.Queue()
        self.ocupado = threading.Event()
        self.playwright = None
        self.nav = {"ctx": None, "page": None}
        self.ultima_url = None
        self.preparado = False
        self.thread = threading.Thread(target=self._laco, daemon=True)
        self.thread.start()

    def enviar(self, pedido):
        self.ocupado.set()
        self.pedidos.put(pedido)

    def encerrar(self, espera=5):
        self.pedidos.put(None)
        self.thread.join(espera)

    # ---------- laço da thread ----------
    def _laco(self):
        while True:
            pedido = self.pedidos.get()
            if pedido is None:
                self._fechar_navegador()
                return
            res = {"como": "erro", "req": None, "pasta": None, "linhas": 0, "salvas": 0,
                   "divergencias": None, "msg": "", "modo": pedido.get("modo")}
            try:
                if pedido.get("acao") == "fila":
                    self._executar_fila(pedido, res)
                else:
                    self._executar(pedido, res)
            except (nucleo.ParadaSolicitada, KeyboardInterrupt) as e:
                print(f"\n⏹ Execução parada{(' (' + str(e) + ')') if str(e) else ''}.")
                res["como"] = "parado"
            except SystemExit as e:
                texto = str(e.code or "").strip()
                print(f"\n{texto}")
                # no aplicativo os caminhos e códigos ficam em Configurações, não no .env
                texto = re.sub(r"ajuste \w+ no \.env", "ajuste em Configurações", texto)
                res["como"], res["msg"] = "erro", texto.replace("✖", "").strip()
            except Exception as e:
                print(f"\n✘ Erro inesperado: {type(e).__name__}: {e}")
                traceback.print_exc()
                res["como"] = "erro"
            finally:
                if nucleo.PASTA_REQ.get("dir"):
                    res["pasta"] = str(nucleo.PASTA_REQ["dir"])
                nucleo.fechar_pasta_requisicao()
                nucleo.PAUSA.clear()
                self.ocupado.clear()
                fila_ui.put(("fim", res))

    def _preparar(self):
        """Uma vez por sessão: log em arquivo, aprendizado pendente e teclas de pausa."""
        if self.preparado:
            return
        log = nucleo.iniciar_log()
        if log:
            print(f"📝 Log desta sessão: {log}")
        nucleo.migrar_arquivos_antigos()
        nucleo.aplicar_pendente(nucleo.carregar_plus(load_workbook(nucleo.CAMINHO_PLANILHA, data_only=True)))
        nucleo.iniciar_teclas()
        self.preparado = True

    def _navegador(self):
        """Abre o Edge na 1ª vez e reabre se ele tiver caído - o login fica salvo entre as notas."""
        if self.playwright is None:
            from playwright.sync_api import sync_playwright
            self.playwright = sync_playwright().start()
        vivo = False
        if self.nav["page"] is not None:
            try:
                self.nav["page"].evaluate("1")
                vivo = True
            except Exception:
                vivo = False
        if not vivo:
            if self.nav["ctx"] is not None:
                try:
                    self.nav["ctx"].close()
                except Exception:
                    pass
            self.nav["ctx"], self.nav["page"] = nucleo.abrir_navegador(self.playwright)
            nucleo.garantir_login(self.nav["page"])
        return self.nav["ctx"], self.nav["page"]

    def _fechar_navegador(self):
        try:
            import trava_coupa
            trava_coupa.soltar("Geração de Pedidos")
        except Exception:
            pass
        try:
            if self.nav["ctx"] is not None:
                self.nav["ctx"].close()
            if self.playwright is not None:
                self.playwright.stop()
        except Exception:
            pass

    # ---------- uma requisição ----------
    def _executar_fila(self, pedido, res):
        """Várias notas: 1) lê cada nota e escolhe os PLUs (as perguntas ficam todas no começo);
        2) lança uma requisição por nota, em sequência, sem precisar de você entre uma e outra."""
        nucleo.PARAR.clear()
        nucleo.PAUSA.clear()
        ESCOLHAS.clear()
        ESCOLHAS.update(pedido)
        _pegar_contexto()
        self._preparar()
        notas = pedido["notas"]
        res["como"], res["fila"] = "fila", []
        print(f"\n{'=' * 60}\n>>> Fila de {len(notas)} notas\n{'=' * 60}")
        if pedido.get("descartar"):
            nucleo._descartar_progresso()
        perfil_nome, perfil = _perfil_da_tela()
        permitir = bool(perfil and perfil.get("permitir_plu_repetido"))
        ctx, page = self._navegador()

        # 1) prepara todas as notas
        prontas = []
        for k, nota in enumerate(notas, start=1):
            if nucleo.PARAR.is_set():
                raise nucleo.ParadaSolicitada("parada pedida")
            nome = os.path.basename(nota)
            item = {"nota": nome, "como": "nada", "req": None, "divergencias": None, "msg": ""}
            res["fila"].append(item)
            print(f"\n{'─' * 60}\n[Nota {k}/{len(notas)}] {nome} — lendo e escolhendo os PLUs\n{'─' * 60}")
            fila_ui.put(("fila", (k, len(notas), nome, "preparando")))
            ESCOLHAS["nota"] = nota
            try:
                wb = load_workbook(nucleo.CAMINHO_PLANILHA, data_only=True)
                config = nucleo.perguntar_configuracao(wb, {"modo": "2", "perfil_nome": perfil_nome,
                                                            "perfil": perfil})
                dados = nucleo.ler_nota_completa(nucleo.lojas_em_cache())
                if not dados:
                    item["msg"] = "não deu para ler a nota"
                    print("  Nada para lançar nesta nota.")
                    continue
                pasta = nucleo.iniciar_pasta_requisicao(nucleo.descricao_requisicao("2"))
                nucleo.guardar_nota_na_pasta()
                itens, cnpj_forn, cc, total_ref = dados
                verificador = nucleo.VerificadorCoupa(ctx) if nucleo.VERIFICAR_NO_COUPA else None
                try:
                    linhas = nucleo.montar_linhas_da_nota(wb, itens, cnpj_forn, cc, verificador,
                                                          permitir_repetido=permitir)
                finally:
                    if verificador:
                        verificador.fechar()
                if linhas:
                    nucleo.aplicar_perfil_nas_linhas(linhas, perfil, config["valor_conta"], config.get("tr", ""))
                    nucleo.ajustar_quantidades(linhas)
                    problemas = nucleo.validar_linhas(linhas)
                    if problemas:
                        print("\n⚠ Problemas encontrados antes de lançar:")
                        for pr in problemas:
                            print("   -", pr)
                        if input("Lançar mesmo assim? [s/n]: ").strip().lower() != "s":
                            linhas = []
                if not linhas:
                    item["msg"] = "nada para lançar (cancelada na revisão)"
                    print("  Nada para lançar nesta nota.")
                    continue
                prontas.append((item, {
                    "inicio": f"{nucleo.datetime.now():%d/%m/%Y %H:%M}", "perfil_nome": perfil_nome,
                    "linhas": linhas, "salvas": [], "contas": [], "url": None, "cabecalho": False,
                    "total_nota": total_ref, "pasta": str(pasta)}))
                item["como"], item["msg"] = "preparada", f"{len(linhas)} linha(s)"
            except (nucleo.ParadaSolicitada, KeyboardInterrupt):
                raise
            except Exception as e:
                item["como"], item["msg"] = "erro", str(e).splitlines()[0][:150] if str(e) else type(e).__name__
                print(f"  ✖ Não deu para preparar esta nota: {item['msg']}")
            finally:
                nucleo.fechar_pasta_requisicao()

        if not prontas:
            print("\nNenhuma nota ficou pronta para lançar.")
            return
        print(f"\n✔ {len(prontas)} de {len(notas)} nota(s) prontas. Lançando uma por vez...")

        # 2) lança uma por uma
        for n, (item, estado) in enumerate(prontas, start=1):
            if nucleo.PARAR.is_set():
                raise nucleo.ParadaSolicitada("parada pedida")
            print(f"\n{'=' * 60}\n>>> Requisição {n}/{len(prontas)} · {item['nota']}\n{'=' * 60}")
            fila_ui.put(("fila", (n, len(prontas), item["nota"], "lançando")))
            CONFERENCIA["divergencias"] = None
            nucleo.iniciar_pasta_requisicao("retomada", existente=estado["pasta"])
            nucleo.salvar_progresso(estado)
            try:
                completo = nucleo.lancar_no_coupa(page, estado, perfil_nome, perfil, url_anterior=self.ultima_url)
                self.ultima_url = estado.get("url") or self.ultima_url
                item["req"] = nucleo._num_requisicao(estado.get("url"))
                item["divergencias"] = CONFERENCIA["divergencias"]
                if completo:
                    nucleo.encerrar_progresso()
                    item["como"] = "ok"
                    print(f"✔ Requisição nº {item['req'] or '?'} concluída ({item['nota']}).")
                else:
                    item["como"] = "incompleto"
                    restantes = [i["nota"] for i, _ in prontas[n:]]
                    print(f"\n⏸ A requisição da nota {item['nota']} ficou com linhas puladas. A fila parou aqui "
                          "para não perder o progresso dela (use 'Continuar de onde parou')."
                          + (f" Não lançadas: {', '.join(restantes)}." if restantes else ""))
                    for i, _ in prontas[n:]:
                        i["como"], i["msg"] = "nao_lancada", "a fila parou antes dela"
                    return
            except (nucleo.ParadaSolicitada, KeyboardInterrupt):
                item["como"] = "parado"
                for i, _ in prontas[n:]:
                    i["como"], i["msg"] = "nao_lancada", "a fila foi parada antes dela"
                raise
            except Exception as e:
                item["como"] = "erro"
                item["msg"] = ("a conexão com o Edge caiu" if nucleo.conexao_caiu(e)
                               else (str(e).splitlines()[0][:150] if str(e) else type(e).__name__))
                if not nucleo.conexao_caiu(e):
                    nucleo._print_erro(self.nav["page"], e)
                for i, _ in prontas[n:]:
                    i["como"], i["msg"] = "nao_lancada", "a fila parou por causa do erro anterior"
                return
            finally:
                if estado.get("url"):
                    item["req"] = nucleo._num_requisicao(estado.get("url"))
                if nucleo.carregar_progresso():
                    nucleo.gravar_resumo(estado, status="interrompida - use 'Continuar de onde parou'")
                nucleo.fechar_pasta_requisicao()

    def _executar(self, pedido, res):
        """Mesmo caminho do main() do terminal, para UMA requisição, com as escolhas da tela."""
        nucleo.PARAR.clear()
        nucleo.PAUSA.clear()
        ESCOLHAS.clear()
        ESCOLHAS.update(pedido)
        CONFERENCIA["divergencias"] = None
        ESTADO_TEXTO["item"] = ""
        _pegar_contexto()
        self._preparar()
        print(f"\n{'=' * 60}\n>>> {pedido.get('titulo', 'Nova requisição')}\n{'=' * 60}")

        wb = load_workbook(nucleo.CAMINHO_PLANILHA, data_only=True)   # relê: a planilha pode ter mudado
        retomar = pedido["acao"] == "retomar"
        if pedido.get("descartar"):
            nucleo._descartar_progresso()
        estado, dados, config = None, None, None

        if retomar:
            estado = nucleo.carregar_progresso()
            if not (estado and estado.get("linhas")):
                print("Não há requisição para continuar.")
                res["como"] = "nada"
                return
            perfil_nome = estado.get("perfil_nome")
            perfil = nucleo.PERFIS.get(perfil_nome) if perfil_nome else None
            nucleo.iniciar_pasta_requisicao("retomada", existente=estado.get("pasta"))
            print("Continuando: " + nucleo.resumo_progresso(estado))
        else:
            modo = pedido["modo"]
            perfil_nome, perfil = _perfil_da_tela()
            config = nucleo.perguntar_configuracao(wb, {"modo": modo, "perfil_nome": perfil_nome,
                                                        "perfil": perfil})
            if modo == "2":
                dados = nucleo.ler_nota_completa(nucleo.lojas_em_cache())
                if not dados:
                    print("Nada para lançar.")
                    res["como"] = "nada"
                    return
            pasta = nucleo.iniciar_pasta_requisicao(nucleo.descricao_requisicao(modo))
            if modo == "2":
                nucleo.guardar_nota_na_pasta()
            print(f"📁 Pasta desta requisição: {pasta}")

        try:
            ctx, page = self._navegador()
            if not retomar:
                modo = config["modo"]
                permitir = bool(perfil and perfil.get("permitir_plu_repetido"))
                pular = modo == "1" and perfil and perfil.get("verificar_plu_planilha") is False
                verificador = (nucleo.VerificadorCoupa(ctx)
                               if nucleo.VERIFICAR_NO_COUPA and not pular else None)
                if modo == "1":
                    linhas = nucleo.ler_planilha(wb, permitir_repetido=permitir)
                    if linhas and verificador and not nucleo.verificar_planilha(linhas, wb, verificador):
                        linhas = []
                else:
                    itens, cnpj_forn, cc, total_ref = dados
                    linhas = nucleo.montar_linhas_da_nota(wb, itens, cnpj_forn, cc, verificador,
                                                          permitir_repetido=permitir)
                if verificador:
                    verificador.fechar()
                if linhas:
                    nucleo.aplicar_perfil_nas_linhas(linhas, perfil, config["valor_conta"], config.get("tr", ""))
                    nucleo.ajustar_quantidades(linhas)
                    problemas = nucleo.validar_linhas(linhas)
                    if problemas:
                        print("\n⚠ Problemas encontrados antes de lançar:")
                        for pr in problemas:
                            print("   -", pr)
                        if input("Lançar mesmo assim? [s/n]: ").strip().lower() != "s":
                            linhas = []
                if not linhas:
                    print("Nada para lançar.")
                    res["como"] = "nada"
                    return
                estado = {"inicio": f"{nucleo.datetime.now():%d/%m/%Y %H:%M}", "perfil_nome": perfil_nome,
                          "linhas": linhas, "salvas": [], "contas": [], "url": None, "cabecalho": False,
                          "total_nota": (total_ref if modo == "2" else None),
                          "pasta": str(nucleo.pasta_atual())}
                nucleo.salvar_progresso(estado)

            completo = nucleo.lancar_no_coupa(page, estado, perfil_nome, perfil, url_anterior=self.ultima_url)
            self.ultima_url = estado.get("url") or self.ultima_url
            res["divergencias"] = CONFERENCIA["divergencias"]
            if completo:
                nucleo.encerrar_progresso()
                print(f"✔ Requisição nº {nucleo._num_requisicao(self.ultima_url) or '?'} concluída.")
                res["como"] = "ok"
            else:
                print("  As linhas puladas continuam no progresso (use 'Continuar de onde parou').")
                res["como"] = "incompleto"

        except (nucleo.ParadaSolicitada, KeyboardInterrupt) as e:
            print(f"\n⏹ Execução parada{(' (' + str(e) + ')') if str(e) else ''}.")
            res["como"] = "parado"
            if estado:
                print(f"  Progresso salvo: {len(estado.get('salvas', []))} de {len(estado['linhas'])} linhas.")
        except SystemExit:
            raise
        except Exception as e:
            res["como"] = "erro"
            if nucleo.conexao_caiu(e):
                print("\n✖ A conexão com o navegador caiu (ele será reaberto na próxima vez).")
                if nucleo.AVISOS_DO_SITE:
                    print(f"  Último aviso do site: {nucleo.AVISOS_DO_SITE[-1]}")
                res["msg"] = "A conexão com o Edge caiu. Ele reabre sozinho na próxima vez."
            else:
                nucleo._print_erro(self.nav["page"], e)
        finally:
            if estado:
                res["req"] = nucleo._num_requisicao(estado.get("url"))
                res["linhas"] = len(estado.get("linhas", []))
                res["salvas"] = len(estado.get("salvas", []))
                if nucleo.carregar_progresso():
                    nucleo.gravar_resumo(estado, status="interrompida - use 'Continuar de onde parou'")


# =====================================================================
#                         CORES E FONTES
# =====================================================================
FUNDO = "#F4F6FA"
CARTAO = "#FFFFFF"
BORDA = "#E3E8EF"
TEXTO = "#1F2937"
SUAVE = "#6B7280"
CINZA_CLARO = "#EEF1F5"
HOVER_NEUTRO = "#E9EDF3"
AZUL = "#2F6FEB"
AZUL_ESCURO = "#2259C7"
AZUL_CLARO = "#EAF1FE"
AZUL_HOVER = "#D9E6FD"
AZUL_DESATIVADO = "#9DB7EE"
VERDE = "#1E9E5A"
VERDE_CLARO = "#E7F6EE"
AMARELO = "#B7791F"
AMARELO_CLARO = "#FDF4E3"
VERMELHO = "#D64545"
VERMELHO_CLARO = "#FDECEC"
FAMILIA = "Segoe UI"


def fonte(tamanho=13, peso="normal"):
    return ctk.CTkFont(family=FAMILIA, size=tamanho, weight=peso)


def fonte_mono(tamanho=11):
    return ctk.CTkFont(family="Consolas", size=tamanho)


def botao_primario(pai, texto, comando, **kw):
    kw.setdefault("height", 38)
    return ctk.CTkButton(pai, text=texto, command=comando, corner_radius=8, fg_color=AZUL,
                         hover_color=AZUL_ESCURO, font=fonte(13, "bold"), **kw)


def botao_secundario(pai, texto, comando, **kw):
    kw.setdefault("height", 38)
    return ctk.CTkButton(pai, text=texto, command=comando, corner_radius=8, fg_color=AZUL_CLARO,
                         hover_color=AZUL_HOVER, text_color=AZUL, font=fonte(13, "bold"), **kw)


def botao_texto(pai, texto, comando, cor=SUAVE, **kw):
    kw.setdefault("height", 30)
    return ctk.CTkButton(pai, text=texto, command=comando, fg_color="transparent",
                         hover_color=HOVER_NEUTRO, text_color=cor, font=fonte(12), **kw)


def botao_perigo(pai, texto, comando, **kw):
    kw.setdefault("height", 38)
    return ctk.CTkButton(pai, text=texto, command=comando, corner_radius=8, fg_color="transparent",
                         border_width=1, border_color=VERMELHO, text_color=VERMELHO,
                         hover_color=VERMELHO_CLARO, font=fonte(13, "bold"), **kw)


BOTOES = {"primario": botao_primario, "secundario": botao_secundario, "perigo": botao_perigo,
          "texto": lambda pai, t, c, **kw: botao_texto(pai, t, c, height=38, **kw)}


def aplicar_icone(janela):
    """Põe o ícone do programa na janela (barra de título e barra de tarefas)."""
    if sys.platform == "win32" and ICONE.exists():
        try:
            janela.iconbitmap(str(ICONE))
        except Exception:
            pass


def abrir_no_windows(caminho):
    if caminho and os.path.exists(caminho) and hasattr(os, "startfile"):
        os.startfile(caminho)


def formatar_tempo(segundos):
    segundos = int(segundos)
    h, resto = divmod(segundos, 3600)
    m, s = divmod(resto, 60)
    return f"{h}h{m:02d}" if h else f"{m:02d}:{s:02d}"


def encurtar(caminho, limite=46):
    return caminho if len(caminho) <= limite else "…" + caminho[-(limite - 1):]


def colorir(caixa, texto):
    """Escreve no CTkTextbox pintando ✔ de verde, ✖ de vermelho e ⚠ de amarelo."""
    for linha in texto.splitlines(keepends=True):
        if "✔" in linha:
            tag = "ok"
        elif "✖" in linha or "✘" in linha or "Erro" in linha:
            tag = "erro"
        elif "⚠" in linha:
            tag = "aviso"
        elif linha.startswith(">>>") or linha.startswith("──"):
            tag = "titulo"
        else:
            tag = None
        caixa.insert("end", linha, tag)


def preparar_tags(caixa):
    caixa.tag_config("ok", foreground=VERDE)
    caixa.tag_config("erro", foreground=VERMELHO)
    caixa.tag_config("aviso", foreground=AMARELO)
    caixa.tag_config("titulo", foreground=AZUL)


# =====================================================================
#                         COMPONENTES DA TELA
# =====================================================================
class Cartao(ctk.CTkFrame):
    def __init__(self, pai, **kw):
        kw.setdefault("fg_color", CARTAO)
        super().__init__(pai, corner_radius=14, border_width=1, border_color=BORDA, **kw)


class Bolinha(ctk.CTkLabel):
    def __init__(self, pai, numero):
        self.numero = str(numero)
        super().__init__(pai, text=self.numero, width=34, height=34, corner_radius=17,
                         fg_color=AZUL_CLARO, text_color=AZUL, font=fonte(15, "bold"))

    def pronto(self, ok):
        if ok:
            self.configure(text="✓", fg_color=VERDE_CLARO, text_color=VERDE)
        else:
            self.configure(text=self.numero, fg_color=AZUL_CLARO, text_color=AZUL)


class PassoEntrada(Cartao):
    """Passo 1: a nota fiscal (arquivo ou texto colado) ou a aba Linhas da planilha."""
    def __init__(self, pai, ao_mudar_modo, ao_escolher, ao_colar, ao_abrir_planilha):
        super().__init__(pai)
        self.grid_columnconfigure(1, weight=1)
        self.bolinha = Bolinha(self, 1)
        self.bolinha.grid(row=0, column=0, rowspan=2, padx=(16, 12), pady=14)

        self.lbl_titulo = ctk.CTkLabel(self, text="", font=fonte(14, "bold"), text_color=TEXTO, anchor="w")
        self.lbl_titulo.grid(row=0, column=1, sticky="sw", pady=(12, 0))
        self.lbl_valor = ctk.CTkLabel(self, text="", font=fonte(12), text_color=SUAVE, anchor="w")
        self.lbl_valor.grid(row=1, column=1, sticky="nw", pady=(0, 12))

        self.seletor = ctk.CTkSegmentedButton(
            self, values=["Nota fiscal", "Planilha"], command=ao_mudar_modo, height=28,
            font=fonte(12, "bold"), selected_color=AZUL, selected_hover_color=AZUL_ESCURO,
            unselected_color="#A3AEBD", unselected_hover_color="#8E9AAB", text_color="#FFFFFF",
            fg_color="#A3AEBD", corner_radius=8)
        self.seletor.grid(row=0, column=2, sticky="e", padx=16, pady=(12, 0))

        self.botoes = ctk.CTkFrame(self, fg_color="transparent")
        self.botoes.grid(row=1, column=2, sticky="e", padx=16, pady=(6, 12))
        self.btn_colar = botao_texto(self.botoes, "Colar texto", ao_colar, cor=AZUL, width=96, height=34)
        self.btn_arquivo = botao_secundario(self.botoes, "Escolher nota", ao_escolher, width=130, height=34)
        self.btn_planilha = botao_secundario(self.botoes, "Abrir planilha", ao_abrir_planilha, width=130, height=34)

    def mostrar(self, modo, descricao, pronto):
        nota = modo == "2"
        self.seletor.set("Nota fiscal" if nota else "Planilha")
        self.lbl_titulo.configure(text="Escolha a nota fiscal" if nota else "Linhas da planilha da macro")
        self.lbl_valor.configure(text=descricao, text_color=TEXTO if pronto else SUAVE)
        self.bolinha.pronto(pronto)
        for b in (self.btn_colar, self.btn_arquivo, self.btn_planilha):
            b.pack_forget()
        if nota:
            self.btn_arquivo.configure(text="Trocar" if pronto else "Escolher nota")
            self.btn_arquivo.pack(side="right")
            self.btn_colar.pack(side="right", padx=(0, 6))
        else:
            self.btn_planilha.pack(side="right")

    def travar(self, travado):
        estado = "disabled" if travado else "normal"
        for b in (self.btn_colar, self.btn_arquivo, self.btn_planilha, self.seletor):
            b.configure(state=estado)


class PassoPerfil(Cartao):
    """Passo 2: perfil pronto do cabeçalho (perfis.json) ou preenchimento à mão."""
    def __init__(self, pai, ao_escolher):
        super().__init__(pai)
        self.grid_columnconfigure(1, weight=1)
        self.bolinha = Bolinha(self, 2)
        self.bolinha.grid(row=0, column=0, rowspan=2, padx=(16, 12), pady=14)
        ctk.CTkLabel(self, text="Cabeçalho da requisição", font=fonte(14, "bold"), text_color=TEXTO,
                     anchor="w").grid(row=0, column=1, sticky="sw", pady=(12, 0))
        self.lbl_valor = ctk.CTkLabel(self, text="", font=fonte(12), text_color=SUAVE, anchor="w")
        self.lbl_valor.grid(row=1, column=1, sticky="nw", pady=(0, 12))
        self.menu = ctk.CTkOptionMenu(self, values=[SEM_PERFIL], command=ao_escolher, width=220, height=34,
                                      corner_radius=8, fg_color=AZUL_CLARO, button_color=AZUL_CLARO,
                                      button_hover_color=AZUL_HOVER, text_color=AZUL, font=fonte(13, "bold"),
                                      dropdown_font=fonte(13), dynamic_resizing=False)
        self.menu.grid(row=0, column=2, rowspan=2, padx=16)

    def mostrar(self, perfis, escolhido):
        valores = list(perfis) + [SEM_PERFIL]
        self.menu.configure(values=valores)
        escolhido = escolhido if escolhido in valores else valores[0]
        self.menu.set(escolhido)
        if escolhido == SEM_PERFIL:
            self.lbl_valor.configure(text="Você preenche no Coupa; depois a automação lança as linhas.")
        else:
            self.lbl_valor.configure(text="A automação preenche o cabeçalho com este perfil.")
        self.bolinha.pronto(True)
        return escolhido

    def travar(self, travado):
        self.menu.configure(state="disabled" if travado else "normal")


class Contador(ctk.CTkFrame):
    """Quadradinho com um número grande e uma legenda. O número 'rola' até o valor novo."""
    def __init__(self, pai, legenda, cor, fundo):
        super().__init__(pai, fg_color=fundo, corner_radius=10)
        self.valor_mostrado = 0
        self.valor_alvo = 0
        self.lbl_numero = ctk.CTkLabel(self, text="0", font=fonte(24, "bold"), text_color=cor)
        self.lbl_numero.pack(pady=(10, 0))
        ctk.CTkLabel(self, text=legenda, font=fonte(12), text_color=cor).pack(pady=(0, 10))

    def definir(self, valor, animar=True):
        self.valor_alvo = max(0, valor)
        if not animar:
            self.valor_mostrado = self.valor_alvo
            self.lbl_numero.configure(text=str(self.valor_alvo))

    def passo_animacao(self):
        if self.valor_mostrado != self.valor_alvo:
            diferenca = self.valor_alvo - self.valor_mostrado
            salto = max(1, abs(diferenca) // 6)
            self.valor_mostrado += salto if diferenca > 0 else -salto
            self.lbl_numero.configure(text=str(self.valor_mostrado))


# =====================================================================
#                              A TELA
# =====================================================================
RE_REQ = re.compile(r"Requisição nº (\d+)")
RE_LINHA_COUPA = re.compile(r"^\[(\d+)/(\d+)\] PLU")
RE_JA_SALVAS = re.compile(r"(\d+) linha\(s\) já salvas antes")
RE_PASTA = re.compile(r"📁 (?:Pasta|Relatórios) desta requisição: (.+)$")
RE_DIVERGENCIAS = re.compile(r"⚠ (\d+) divergência")

ETAPAS = [("nota", "Nota"), ("plu", "PLUs"), ("coupa", "Coupa"), ("conferencia", "Conferência")]
TEXTOS_ETAPA = {
    "nota": ("Lendo a nota", "Itens, fornecedor e loja. Confira na janela que vai abrir."),
    "planilha": ("Lendo a planilha", "Linhas da aba Linhas da planilha da macro."),
    "plu": ("Escolhendo os PLUs", "Cada PLU é conferido no Coupa antes de entrar na requisição."),
    "coupa": ("Lançando no Coupa", "O Edge trabalha sozinho. Não mexa nele enquanto isso."),
    "conferencia": ("Conferindo com a nota", "Lendo as linhas lançadas e comparando valor e centro de custo."),
}


class App(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=FUNDO)
        ctk.set_appearance_mode("light")
        self.title("Geração de Pedidos" + (f"  ·  versão {VERSAO}" if VERSAO else ""))
        aplicar_icone(self)
        self.minsize(700, 640)
        self._centralizar(780, 900)

        self.cfg = carregar_config()
        aplicar_no_motor(self.cfg)
        self.motor = Motor()
        self.modo = self.cfg.get("modo", "2")
        self.nota = ""                         # caminho do arquivo ou texto colado
        self.notas = []                        # fila: vários arquivos escolhidos de uma vez
        self.nota_desc = ""
        self.perfil = self.cfg.get("perfil", "")
        self.pasta_req = None
        self.ultimo_resultado = None

        self.contagem = {"salvas": 0, "total": 0, "erro": 0}
        self.etapa_atual = None
        self.etapas_vistas = []
        self.modo_execucao = None
        self.inicio_execucao = None
        self.alvo_barra = 0.0

        # área rolável: a janela funciona mesmo em telas pequenas de notebook
        self.corpo = ctk.CTkScrollableFrame(self, fg_color="transparent", scrollbar_button_color="#DCE1E8",
                                            scrollbar_button_hover_color="#B8C0CC")
        self.corpo.pack(fill="both", expand=True, padx=14, pady=10)
        self.miolo = ctk.CTkFrame(self.corpo, fg_color="transparent")
        self.miolo.pack(fill="both", expand=True, padx=14, pady=8)

        self._montar_cabecalho()
        self._montar_pendente()
        self._montar_passos()
        self._montar_botao_principal()
        self._montar_outras_opcoes()
        self._montar_andamento()
        self._montar_detalhes()

        self._mostrar_passos()
        self._verificar_pendente()
        self.protocol("WM_DELETE_WINDOW", self._ao_fechar)

        self.after(100, self._processar_fila)
        self.after(16, self._animar)
        self.after(1000, self._atualizar_relogio)
        if falta_configurar():
            self.after(400, self._primeira_configuracao)

    def _centralizar(self, largura, altura):
        self.update_idletasks()
        altura = min(altura, self.winfo_screenheight() - 80)
        x = max(0, (self.winfo_screenwidth() - largura) // 2)
        y = max(0, (self.winfo_screenheight() - altura) // 2 - 20)
        self.geometry(f"{largura}x{altura}+{x}+{y}")

    # ---------- montagem ----------
    def _montar_cabecalho(self):
        topo = ctk.CTkFrame(self.miolo, fg_color="transparent")
        topo.pack(fill="x", pady=(0, 18))
        ctk.CTkLabel(topo, text="GP", font=fonte(18, "bold"), width=52, height=52, corner_radius=14,
                     fg_color=AZUL, text_color="#FFFFFF").pack(side="left", padx=(0, 14))
        textos = ctk.CTkFrame(topo, fg_color="transparent")
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="Geração de Pedidos", font=fonte(22, "bold"),
                     text_color=TEXTO, anchor="w").pack(anchor="w")
        ctk.CTkLabel(textos, text="Da nota fiscal à requisição no Coupa, com os PLUs já escolhidos.",
                     font=fonte(13), text_color=SUAVE, anchor="w").pack(anchor="w")
        self.btn_config = botao_texto(topo, "⚙  Configurações", self._abrir_configuracoes, width=130)
        self.btn_config.pack(side="right")

    def _montar_pendente(self):
        """Aviso de requisição que não terminou (o progresso salvo do main.py)."""
        self.cartao_pendente = Cartao(self.miolo, fg_color=AMARELO_CLARO)
        c = self.cartao_pendente
        c.configure(border_color="#F3DDB3")
        ctk.CTkLabel(c, text="Uma requisição não terminou", font=fonte(14, "bold"), text_color=AMARELO,
                     anchor="w").pack(fill="x", padx=18, pady=(14, 0))
        self.lbl_pendente = ctk.CTkLabel(c, text="", font=fonte(12), text_color=TEXTO, anchor="w",
                                         justify="left", wraplength=640)
        self.lbl_pendente.pack(fill="x", padx=18, pady=(2, 0))
        botoes = ctk.CTkFrame(c, fg_color="transparent")
        botoes.pack(fill="x", padx=18, pady=(8, 14))
        self.btn_retomar_pendente = botao_primario(botoes, "Continuar de onde parou", self._retomar,
                                                   width=200, height=34)
        self.btn_retomar_pendente.pack(side="left")
        self.btn_descartar = botao_texto(botoes, "Descartar", self._descartar_pendente, height=34, width=90)
        self.btn_descartar.pack(side="left", padx=8)

    def _montar_passos(self):
        self.passo_entrada = PassoEntrada(self.miolo, self._mudar_modo, self._escolher_nota, self._colar_nota,
                                          self._abrir_planilha)
        self.passo_entrada.pack(fill="x", pady=(0, 10))
        self.passo_perfil = PassoPerfil(self.miolo, self._escolher_perfil)
        self.passo_perfil.pack(fill="x", pady=(0, 18))

    def _montar_botao_principal(self):
        self.btn_principal = ctk.CTkButton(
            self.miolo, text="Lançar requisição", height=56, corner_radius=12, fg_color=AZUL,
            hover_color=AZUL_ESCURO, text_color_disabled="#FFFFFF", font=fonte(17, "bold"),
            command=self._lancar)
        self.btn_principal.pack(fill="x")
        self.lbl_dica = ctk.CTkLabel(self.miolo, text="", font=fonte(12), text_color=SUAVE)
        self.lbl_dica.pack(pady=(6, 0))

    def _montar_outras_opcoes(self):
        self.btn_mais = botao_texto(self.miolo, "Outras opções  ▾", self._alternar_opcoes, cor=AZUL, width=150)
        self.btn_mais.pack(pady=(4, 0))
        self.painel_opcoes = ctk.CTkFrame(self.miolo, fg_color="transparent")
        opcoes = [
            ("Planilha da macro", "Abas Linhas e PLUs, e o que a automação aprendeu", self._abrir_planilha),
            ("Relatórios", "Uma pasta por requisição: resumo, conferência e prints", self._abrir_relatorios),
            ("Logs", "Registro completo de cada sessão, para quem cuida da automação", self._abrir_logs),
        ]
        for c, (titulo, dica, funcao) in enumerate(opcoes):
            self.painel_opcoes.grid_columnconfigure(c, weight=1, uniform="opcoes")
            caixa = Cartao(self.painel_opcoes)
            caixa.grid(row=0, column=c, sticky="nsew", padx=(0 if c == 0 else 5, 0 if c == 2 else 5))
            ctk.CTkButton(caixa, text=titulo, height=30, corner_radius=8, fg_color="transparent",
                          hover_color=AZUL_CLARO, text_color=AZUL, font=fonte(13, "bold"),
                          command=funcao).pack(fill="x", padx=8, pady=(8, 0))
            ctk.CTkLabel(caixa, text=dica, font=fonte(11), text_color=SUAVE,
                         wraplength=180).pack(padx=8, pady=(0, 10))

    def _montar_andamento(self):
        self.cartao_andamento = Cartao(self.miolo)
        c = self.cartao_andamento

        topo = ctk.CTkFrame(c, fg_color="transparent")
        topo.pack(fill="x", padx=18, pady=(16, 6))
        self.chips = {}
        for i, (chave, nome) in enumerate(ETAPAS):
            chip = ctk.CTkLabel(topo, text=f" {i + 1}  {nome} ", font=fonte(12, "bold"), corner_radius=12,
                                height=26, fg_color=CINZA_CLARO, text_color=SUAVE)
            chip.pack(side="left", padx=(0, 6))
            self.chips[chave] = chip
            if i < len(ETAPAS) - 1:
                ctk.CTkLabel(topo, text="›", text_color="#B8C0CC", font=fonte(15)).pack(side="left", padx=(0, 6))
        self.lbl_relogio = ctk.CTkLabel(topo, text="", font=fonte(12), text_color=SUAVE)
        self.lbl_relogio.pack(side="right")
        self.lbl_req = ctk.CTkLabel(topo, text="", font=fonte(12, "bold"), text_color=TEXTO)
        self.lbl_req.pack(side="right", padx=(0, 12))

        self.lbl_titulo = ctk.CTkLabel(c, text="", font=fonte(20, "bold"), text_color=TEXTO, anchor="w")
        self.lbl_titulo.pack(fill="x", padx=18, pady=(10, 0))
        self.lbl_sub = ctk.CTkLabel(c, text="", font=fonte(13), text_color=SUAVE, anchor="w", justify="left",
                                    wraplength=640)
        self.lbl_sub.pack(fill="x", padx=18)

        self.barra = ctk.CTkProgressBar(c, height=12, corner_radius=6, progress_color=AZUL, fg_color="#E6EAF0")
        self.barra.set(0)
        self.barra.pack(fill="x", padx=18, pady=(12, 14))

        tiles = ctk.CTkFrame(c, fg_color="transparent")
        tiles.pack(fill="x", padx=18)
        for i in range(3):
            tiles.grid_columnconfigure(i, weight=1, uniform="tiles")
        self.ct_salvas = Contador(tiles, "linhas salvas", VERDE, VERDE_CLARO)
        self.ct_faltam = Contador(tiles, "faltam", AMARELO, AMARELO_CLARO)
        self.ct_erro = Contador(tiles, "com problema", VERMELHO, VERMELHO_CLARO)
        self.contadores = (self.ct_salvas, self.ct_faltam, self.ct_erro)
        for i, t in enumerate(self.contadores):
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 5, 0 if i == 2 else 5))

        rodape = ctk.CTkFrame(c, fg_color="transparent")
        rodape.pack(fill="x", padx=18, pady=16)
        # durante a execução
        self.btn_parar = botao_perigo(rodape, "Parar", self._parar, width=90, height=36)
        self.btn_pausar = botao_secundario(rodape, "Pausar", self._pausar, width=100, height=36)
        # no fim
        self.btn_outra = botao_primario(rodape, "Lançar outra nota", self._outra_nota, width=170, height=36)
        self.btn_retomar = botao_primario(rodape, "Continuar de onde parou", self._retomar, width=200, height=36)
        # sempre
        self.btn_resumo = botao_secundario(rodape, "Abrir resumo", self._abrir_resumo, width=120, height=36)
        self.btn_resumo.pack(side="right")
        self.btn_pasta = botao_secundario(rodape, "Abrir pasta", self._abrir_pasta_req, width=110, height=36)
        self.btn_pasta.pack(side="right", padx=8)

    def _montar_detalhes(self):
        self.btn_detalhes = botao_texto(self.miolo, "Ver detalhes técnicos  ▾", self._alternar_detalhes)
        self.caixa_log = ctk.CTkTextbox(self.miolo, height=240, corner_radius=10, border_width=1,
                                        border_color=BORDA, fg_color=CARTAO, text_color="#374151",
                                        font=fonte_mono(), wrap="word")
        preparar_tags(self.caixa_log)
        self.caixa_log.configure(state="disabled")

    # ---------- mostrar / esconder ----------
    def _alternar_opcoes(self):
        if self.painel_opcoes.winfo_ismapped():
            self.painel_opcoes.pack_forget()
            self.btn_mais.configure(text="Outras opções  ▾")
        else:
            self.painel_opcoes.pack(fill="x", pady=(6, 0), after=self.btn_mais)
            self.btn_mais.configure(text="Outras opções  ▴")

    def _alternar_detalhes(self):
        if self.caixa_log.winfo_ismapped():
            self.caixa_log.pack_forget()
            self.btn_detalhes.configure(text="Ver detalhes técnicos  ▾")
        else:
            self.caixa_log.pack(fill="both", expand=True, pady=(4, 0))
            self.btn_detalhes.configure(text="Esconder detalhes técnicos  ▴")
            self.after(50, lambda: self.corpo._parent_canvas.yview_moveto(1.0))

    def _mostrar_andamento(self):
        if not self.cartao_andamento.winfo_ismapped():
            self.cartao_andamento.pack(fill="x", pady=(18, 0))
            self.btn_detalhes.pack(pady=(8, 0))
        if self.painel_opcoes.winfo_ismapped():
            self._alternar_opcoes()

    def _mostrar_passos(self):
        if self.modo == "2":
            pronto = bool(self.nota or self.notas)
            desc = self.nota_desc if pronto else "XML, PDF ou foto da nota — ou cole o texto do PDF"
            self.lbl_dica.configure(text="Lê a nota, escolhe e confere os PLUs, lança no Coupa e confere no fim.")
        else:
            planilha = nucleo.CAMINHO_PLANILHA or ""
            pronto = bool(planilha) and os.path.isfile(planilha)
            desc = (f"Aba Linhas   ·   {os.path.basename(planilha)}" if pronto
                    else "Escolha a planilha da macro em Configurações")
            self.lbl_dica.configure(text="Lança no Coupa as linhas da aba Linhas e confere no fim.")
        self.passo_entrada.mostrar(self.modo, desc, pronto)
        if not self.motor.ocupado.is_set():
            self.btn_principal.configure(text=self._texto_lancar())
        self.perfil = self.passo_perfil.mostrar(list(nucleo.PERFIS), self.perfil)

    def _verificar_pendente(self):
        estado = None
        if nucleo.CAMINHO_PLANILHA and os.path.isfile(nucleo.CAMINHO_PLANILHA):
            try:
                estado = nucleo.carregar_progresso()
            except Exception:
                estado = None
        if estado and estado.get("linhas"):
            total, salvas = len(estado["linhas"]), len(estado.get("salvas", []))
            req = nucleo._num_requisicao(estado.get("url"))
            texto = (f"{'Requisição nº ' + req if req else 'Requisição ainda não aberta no Coupa'}   ·   "
                     f"{salvas} de {total} linhas salvas   ·   iniciada em {estado.get('inicio', '?')}   ·   "
                     f"perfil {estado.get('perfil_nome') or 'manual'}")
            self.lbl_pendente.configure(text=texto)
            if not self.cartao_pendente.winfo_ismapped():
                self.cartao_pendente.pack(fill="x", pady=(0, 12), before=self.passo_entrada)
            return True
        self.cartao_pendente.pack_forget()
        return False

    # ---------- escolhas ----------
    def _salvar_escolhas(self):
        self.cfg["modo"] = self.modo
        self.cfg["perfil"] = self.perfil
        salvar_config(self.cfg)

    def _mudar_modo(self, valor):
        self.modo = "2" if valor == "Nota fiscal" else "1"
        self._salvar_escolhas()
        self._mostrar_passos()

    def _escolher_perfil(self, valor):
        self.perfil = valor
        self._salvar_escolhas()
        self._mostrar_passos()

    def _escolher_nota(self):
        inicial = self.cfg.get("pasta_notas") or None
        caminhos = filedialog.askopenfilenames(
            title="Nota fiscal (selecione várias para lançar em fila)", initialdir=inicial,
            filetypes=[("Nota fiscal", "*.xml *.pdf *.png *.jpg *.jpeg *.tif *.tiff *.bmp"),
                       ("XML da NF-e", "*.xml"), ("PDF", "*.pdf"), ("Todos", "*.*")])
        caminhos = [os.path.normpath(c) for c in (caminhos or [])]
        if len(caminhos) > 1:                  # fila: uma requisição por nota, uma depois da outra
            self.notas = caminhos
            self.nota = ""
            pasta = os.path.dirname(caminhos[0])
            self.nota_desc = f"Fila   ·   {len(caminhos)} notas   ·   {encurtar(pasta, 34)}"
            self.cfg["pasta_notas"] = pasta
            salvar_config(self.cfg)
            self._mostrar_passos()
            return
        self.notas = []
        caminho = caminhos[0] if caminhos else ""
        if caminho:
            caminho = os.path.normpath(caminho)
            self.nota = caminho
            tipo = {".xml": "XML", ".pdf": "PDF"}.get(Path(caminho).suffix.lower(), "Imagem")
            self.nota_desc = f"{tipo}   ·   {os.path.basename(caminho)}   ·   {encurtar(os.path.dirname(caminho), 34)}"
            self.cfg["pasta_notas"] = os.path.dirname(caminho)
            salvar_config(self.cfg)
            self._mostrar_passos()

    def _colar_nota(self):
        janela = DialogoColarTexto(self)
        if janela.resultado:
            self.notas = []
            self.nota = janela.resultado
            n = len([l for l in janela.resultado.splitlines() if l.strip()])
            tipo = "XML colado" if nucleo.eh_xml_nfe(janela.resultado) else "Texto colado"
            self.nota_desc = f"{tipo}   ·   {n} linhas"
            self._mostrar_passos()

    def _abrir_configuracoes(self, aviso=""):
        janela = DialogoConfiguracoes(self, self.cfg, aviso)
        if janela.resultado is not None:
            self.cfg.update(janela.resultado)
            salvar_config(self.cfg)
            aplicar_no_motor(self.cfg)
            self._mostrar_passos()
            self._verificar_pendente()

    def _primeira_configuracao(self):
        faltam = falta_configurar()
        if faltam:
            self._abrir_configuracoes("Para começar, preencha " + " e ".join(
                [", ".join(faltam[:-1]), faltam[-1]] if len(faltam) > 1 else faltam) + ".")

    # ---------- abrir arquivos e pastas ----------
    def _abrir_planilha(self):
        if nucleo.CAMINHO_PLANILHA and os.path.isfile(nucleo.CAMINHO_PLANILHA):
            abrir_no_windows(nucleo.CAMINHO_PLANILHA)
        else:
            self._abrir_configuracoes("Escolha a planilha da macro.")

    def _abrir_relatorios(self):
        try:
            abrir_no_windows(str(nucleo.pasta_base()))
        except Exception:
            DialogoAviso(self, "Relatórios", "Escolha a planilha da macro em Configurações primeiro.")

    def _abrir_logs(self):
        try:
            abrir_no_windows(str(nucleo.pasta_base() / "_logs"))
        except Exception:
            pass

    def _abrir_pasta_req(self):
        if self.pasta_req and os.path.isdir(self.pasta_req):
            abrir_no_windows(self.pasta_req)
        else:
            self._abrir_relatorios()

    def _abrir_resumo(self):
        resumo = os.path.join(self.pasta_req, "resumo.txt") if self.pasta_req else ""
        if resumo and os.path.isfile(resumo):
            abrir_no_windows(resumo)
        else:
            DialogoAviso(self, "Resumo", "O resumo aparece aqui quando a requisição terminar.")

    # ---------- execução ----------
    def _lancar(self):
        if self.motor.ocupado.is_set():
            return
        faltam = falta_configurar()
        if faltam:
            self._primeira_configuracao()
            return
        if self.modo == "2" and self.notas:
            self._lancar_fila()
            return
        if self.modo == "2":
            if not self.nota:
                DialogoAviso(self, "Falta a nota", "Primeiro escolha a nota fiscal (passo 1).")
                return
            if "\n" not in self.nota and not os.path.isfile(self.nota):
                DialogoAviso(self, "Nota não encontrada", f"O arquivo não existe mais:\n{self.nota}")
                return
            regioes = nucleo.CAMINHO_REGIOES
            if not (regioes and os.path.exists(regioes)):
                self._abrir_configuracoes("Escolha a planilha de regiões (CNPJ e centro de custo das lojas).")
                return
        descartar = False
        if self._verificar_pendente():
            if not DialogoConfirmar(self, "Começar uma requisição nova?",
                                    "A requisição que não terminou será descartada (o progresso dela vai para "
                                    "a pasta de controle). Para terminar ela, use 'Continuar de onde parou'.",
                                    sim="Descartar e começar", nao="Voltar", largura=480, altura=220).resultado:
                return
            descartar = True
        titulo = "Nova requisição · " + ("nota " + self.nota_desc.split("   ·   ")[1] if self.modo == "2" and
                                         "   ·   " in self.nota_desc else "planilha" if self.modo == "1" else "nota")
        self._iniciar({"acao": "lancar", "modo": self.modo, "nota": self.nota, "perfil": self.perfil,
                       "descartar": descartar, "titulo": titulo})

    def _lancar_fila(self):
        faltando = [n for n in self.notas if not os.path.isfile(n)]
        if faltando:
            DialogoAviso(self, "Nota não encontrada", f"O arquivo não existe mais:\n{faltando[0]}")
            return
        regioes = nucleo.CAMINHO_REGIOES
        if not (regioes and os.path.exists(regioes)):
            self._abrir_configuracoes("Escolha a planilha de regiões (CNPJ e centro de custo das lojas).")
            return
        manual = self.perfil not in nucleo.PERFIS
        texto = (f"{len(self.notas)} notas, uma requisição para cada. Primeiro o aplicativo lê todas e escolhe "
                 "os PLUs (as perguntas aparecem nessa parte); depois lança uma por vez no Coupa.")
        if manual:
            texto += ("\n\nO cabeçalho está como 'Preencher à mão': a cada requisição ele vai parar e esperar "
                      "você preencher. Para a fila andar sozinha, escolha um perfil no passo 2.")
        descartar = False
        if self._verificar_pendente():
            texto += "\n\nA requisição que não terminou será descartada."
            descartar = True
        if not DialogoConfirmar(self, "Lançar em fila?", texto, sim="Lançar a fila", nao="Voltar",
                                largura=520, altura=290 if manual else 230).resultado:
            return
        self._iniciar({"acao": "fila", "modo": "2", "notas": list(self.notas), "perfil": self.perfil,
                       "descartar": descartar, "titulo": f"Fila de {len(self.notas)} notas"})

    def _retomar(self):
        if self.motor.ocupado.is_set():
            return
        if falta_configurar():
            self._primeira_configuracao()
            return
        self._iniciar({"acao": "retomar", "modo": None, "titulo": "Continuando a requisição que não terminou"})

    def _descartar_pendente(self):
        if DialogoConfirmar(self, "Descartar a requisição?", "O progresso dela sai daqui (fica guardado na pasta "
                            "de controle). O que já foi lançado no Coupa continua lá.",
                            sim="Descartar", nao="Voltar", largura=460, altura=210).resultado:
            nucleo._descartar_progresso()
            self._verificar_pendente()

    def _iniciar(self, pedido):
        self._preparar_andamento(pedido)
        self.motor.enviar(pedido)

    def _preparar_andamento(self, pedido):
        self.contagem = {"salvas": 0, "total": 0, "erro": 0}
        for ct in self.contadores:
            ct.definir(0, animar=False)
        self.etapa_atual = None
        self.etapas_vistas = []
        self.pasta_req = None
        self.modo_execucao = pedido.get("modo")
        self.chips["nota"].configure(text=" 1  " + ("Planilha" if pedido.get("modo") == "1" else "Nota") + " ")
        self._pintar_chips()
        self.lbl_req.configure(text="")
        self.barra.configure(progress_color=AZUL)
        self.alvo_barra = 0.0
        self._barra_indeterminada(True)
        self.lbl_titulo.configure(text="Preparando...")
        self.lbl_sub.configure(text="Abrindo a planilha da macro.")
        self.caixa_log.configure(state="normal")
        self.caixa_log.delete("1.0", "end")
        self.caixa_log.configure(state="disabled")
        for b in (self.btn_outra, self.btn_retomar):
            b.pack_forget()
        self.btn_parar.configure(state="normal", text="Parar")
        self.btn_pausar.configure(text="Pausar")
        self.btn_parar.pack(side="left")
        self.btn_pausar.pack(side="left", padx=8)
        self._travar_tela(True)
        self.inicio_execucao = time.time()
        self.lbl_relogio.configure(text="⏱ 00:00")
        self.cartao_pendente.pack_forget()
        self._mostrar_andamento()

    def _travar_tela(self, travar):
        self.btn_principal.configure(state="disabled" if travar else "normal")
        self.passo_entrada.travar(travar)
        self.passo_perfil.travar(travar)
        self.btn_config.configure(state="disabled" if travar else "normal")
        for b in (self.btn_retomar_pendente, self.btn_descartar):
            b.configure(state="disabled" if travar else "normal")
        if travar:
            self.btn_principal.configure(text="Trabalhando...", fg_color=AZUL_DESATIVADO)
        else:
            self.btn_principal.configure(text=self._texto_lancar(), fg_color=AZUL)

    def _texto_lancar(self):
        return (f"Lançar fila  ·  {len(self.notas)} notas" if self.modo == "2" and self.notas
                else "Lançar requisição")

    def _pausar(self):
        if nucleo.PAUSA.is_set():
            nucleo.PAUSA.clear()
            print("\n▶ Continuando...")
        else:
            nucleo.PAUSA.set()
            print("\n⏸ Pausa pedida — a automação para no próximo ponto seguro.")
            self.lbl_sub.configure(text="Pausando no próximo ponto seguro... Pode mexer no Coupa à mão "
                                        "e depois clicar em Continuar.")
        self._atualizar_botao_pausa()

    def _atualizar_botao_pausa(self):
        self.btn_pausar.configure(text="Continuar" if nucleo.PAUSA.is_set() else "Pausar")

    def _parar(self):
        if self.motor.ocupado.is_set() and DialogoConfirmar(
                self, "Parar agora?", "A automação termina o passo atual e para. O progresso fica salvo "
                "para continuar depois de onde parou.", sim="Parar", nao="Continuar").resultado:
            nucleo.PARAR.set()
            nucleo.PAUSA.clear()
            self.btn_parar.configure(state="disabled", text="Parando...")
            self.lbl_sub.configure(text="Parando no próximo ponto seguro...")

    def _ao_fechar(self):
        if self.motor.ocupado.is_set():
            if not DialogoConfirmar(self, "A automação ainda está rodando",
                                    "Se fechar agora, ela para. O progresso fica salvo para continuar depois.",
                                    sim="Fechar mesmo assim", nao="Voltar").resultado:
                return
            nucleo.PARAR.set()
            self.destroy()
            return
        self.motor.encerrar()
        self.destroy()

    def _outra_nota(self):
        self.cartao_andamento.pack_forget()
        self.btn_detalhes.pack_forget()
        if self.caixa_log.winfo_ismapped():
            self._alternar_detalhes()
        self.corpo._parent_canvas.yview_moveto(0)
        if self.modo == "2":
            self._escolher_nota()

    def _finalizar(self, res):
        self._barra_indeterminada(False)
        self.btn_parar.pack_forget()
        self.btn_pausar.pack_forget()
        self._travar_tela(False)
        duracao = formatar_tempo(time.time() - self.inicio_execucao) if self.inicio_execucao else ""
        self.inicio_execucao = None
        self.lbl_relogio.configure(text=f"⏱ {duracao}" if duracao else "")
        self.pasta_req = res.get("pasta") or self.pasta_req
        self.ultimo_resultado = res
        if res.get("req"):
            self.lbl_req.configure(text=f"REQ {res['req']}")
        pendente = self._verificar_pendente()

        como, req = res.get("como"), res.get("req")
        nome_req = f"Requisição nº {req}" if req else "Requisição"
        if res.get("linhas"):
            self.contagem["total"] = res["linhas"]
            self.contagem["salvas"] = res["salvas"]
            self._atualizar_contadores()

        if como == "fila":
            itens = res.get("fila") or []
            ok = [i for i in itens if i["como"] == "ok"]
            com_div = [i for i in ok if i.get("divergencias")]
            print(f"\n{'=' * 60}\nResultado da fila:")
            for i in itens:
                situ = {"ok": "✔ lançada", "incompleto": "⏸ faltaram linhas", "erro": "✖ erro",
                        "nada": "– não lançada", "nao_lancada": "– não lançada", "parado": "⏹ parada",
                        "preparada": "– não lançada"}.get(i["como"], i["como"])
                extra = f"REQ {i['req']}" if i.get("req") else ""
                if i.get("divergencias"):
                    extra += f" · {i['divergencias']} divergência(s)"
                print(f"  {situ:<20} {i['nota']:<40} {extra} {('· ' + i['msg']) if i.get('msg') else ''}")
            todas = len(ok) == len(itens) and not com_div
            self._resultado(VERDE if todas else AMARELO, len(ok) / len(itens) if itens else 0,
                            f"Fila: {len(ok)} de {len(itens)} requisição(ões) lançada(s)" + ("  ✓" if todas else ""),
                            "Veja nota por nota em 'Ver detalhes técnicos'."
                            + (f" {len(com_div)} com divergência na conferência." if com_div else ""))
            if all(i["como"] == "ok" for i in itens):
                self.notas, self.nota_desc = [], ""
                self._mostrar_passos()
            self.btn_outra.configure(text="Lançar outras notas")
            self.btn_outra.pack(side="left")
        elif como == "ok":
            div = res.get("divergencias")
            for chave in self.etapas_vistas:
                self.chips[chave].configure(fg_color=VERDE_CLARO, text_color=VERDE)
            if div:
                self._resultado(AMARELO, 1.0, f"{nome_req} lançada com {div} divergência(s)",
                                "Elas estão no resumo da requisição (Abrir resumo).")
            elif div is None:
                self._resultado(AMARELO, 1.0, f"{nome_req} lançada",
                                "A conferência automática não terminou. Confira as linhas à mão no Coupa.")
            else:
                self._resultado(VERDE, 1.0, f"{nome_req} concluída  ✓",
                                f"{res.get('salvas', 0)} linha(s) lançada(s) e conferida(s) com a nota.")
            if self.modo == "2" and res.get("modo") == "2":     # a nota já foi usada
                self.nota, self.nota_desc = "", ""
                self._mostrar_passos()
            self.btn_outra.configure(text="Lançar outra nota" if self.modo == "2" else "Nova requisição")
            self.btn_outra.pack(side="left")
        elif como == "incompleto":
            fracao = res["salvas"] / res["linhas"] if res.get("linhas") else 0
            self._resultado(AMARELO, fracao, f"{nome_req}: faltaram linhas",
                            "As linhas puladas ficaram guardadas. Corrija no Coupa e use 'Continuar de onde parou'.")
        elif como == "parado":
            self._resultado(AMARELO, self.barra.get(), "Parado",
                            "O progresso ficou salvo." + (" Use 'Continuar de onde parou' quando quiser."
                                                          if pendente else ""))
        elif como == "nada":
            self._resultado(SUAVE, 0, "Nada foi lançado",
                            "A requisição foi cancelada antes de abrir o Coupa. Veja o motivo em 'Ver detalhes técnicos'.")
            self.btn_outra.configure(text="Escolher outra nota" if self.modo == "2" else "Voltar")
            self.btn_outra.pack(side="left")
        else:
            self._resultado(VERMELHO, self.barra.get(), "Algo deu errado",
                            res.get("msg") or "Abra 'Ver detalhes técnicos' e tire um print para quem cuida "
                                              "da automação. O progresso ficou salvo.")
        if pendente and como != "ok":
            self.btn_retomar.pack(side="left")

        # chama a atenção quando termina, mesmo se a janela estiver atrás de outras
        self.bell()
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)
        self.after(400, lambda: self.attributes("-topmost", False))

    def _resultado(self, cor, fracao, titulo, sub):
        self.barra.configure(progress_color=cor if cor != SUAVE else "#B8C0CC")
        self.alvo_barra = fracao
        self.lbl_titulo.configure(text=titulo)
        self.lbl_sub.configure(text=sub)

    # ---------- animação e relógio ----------
    def _barra_indeterminada(self, ligar):
        if ligar:
            self.barra.configure(mode="indeterminate")
            self.barra.start()
        else:
            self.barra.stop()
            self.barra.configure(mode="determinate")
            self.barra.set(self.alvo_barra)

    def _animar(self):
        if self.barra.cget("mode") == "determinate":
            atual = self.barra.get()
            if abs(self.alvo_barra - atual) > 0.002:
                self.barra.set(atual + (self.alvo_barra - atual) * 0.18)
        for ct in self.contadores:
            ct.passo_animacao()
        self.after(16, self._animar)

    def _atualizar_relogio(self):
        if self.inicio_execucao:
            self.lbl_relogio.configure(text=f"⏱ {formatar_tempo(time.time() - self.inicio_execucao)}")
            self._atualizar_botao_pausa()       # a pausa também pode vir da tecla F8
        self.after(1000, self._atualizar_relogio)

    def _pintar_chips(self):
        for chave, chip in self.chips.items():
            if chave == self.etapa_atual:
                chip.configure(fg_color=AZUL_CLARO, text_color=AZUL)
            elif chave in self.etapas_vistas:
                chip.configure(fg_color=VERDE_CLARO, text_color=VERDE)
            else:
                chip.configure(fg_color=CINZA_CLARO, text_color=SUAVE)

    def _atualizar_contadores(self):
        c = self.contagem
        self.ct_salvas.definir(c["salvas"])
        self.ct_faltam.definir(max(0, c["total"] - c["salvas"]))
        self.ct_erro.definir(c["erro"])

    # ---------- mensagens do motor ----------
    def _processar_fila(self):
        try:
            for _ in range(500):          # não trava a tela se chegar muita mensagem de uma vez
                tipo, dado = fila_ui.get_nowait()
                if tipo == "log":
                    self._receber_log(dado)
                elif tipo == "etapa":
                    self._mudar_etapa(dado)
                elif tipo == "input":
                    self._responder_pergunta(dado)
                elif tipo == "fim":
                    self._finalizar(dado)
                elif tipo == "fila":
                    k, total, nome, fase = dado
                    self.lbl_req.configure(text=f"Nota {k}/{total}")
                    if fase == "lançando":
                        self.contagem = {"salvas": 0, "total": 0, "erro": 0}
                        self._atualizar_contadores()
        except queue.Empty:
            pass
        self.after(60, self._processar_fila)

    def _mudar_etapa(self, chave):
        if chave == self.etapa_atual:
            return
        self.etapa_atual = chave
        if chave not in self.etapas_vistas:
            self.etapas_vistas.append(chave)
        self._pintar_chips()
        textos = TEXTOS_ETAPA["planilha" if chave == "nota" and self.modo_execucao == "1" else chave]
        self.lbl_titulo.configure(text=textos[0])
        self.lbl_sub.configure(text=textos[1])
        self.alvo_barra = 0.0
        if chave in ("nota", "conferencia"):
            self._barra_indeterminada(True)
        else:
            self._barra_indeterminada(False)
            self.barra.set(0)

    def _receber_log(self, texto):
        self.caixa_log.configure(state="normal")
        colorir(self.caixa_log, texto)
        self.caixa_log.see("end")
        self.caixa_log.configure(state="disabled")
        if not self.inicio_execucao:
            return

        c = self.contagem
        for linha in texto.splitlines():
            m = RE_REQ.search(linha)
            if m:
                self.lbl_req.configure(text=f"REQ {m[1]}")
            m = RE_PASTA.search(linha)
            if m:
                self.pasta_req = m[1].strip()
            m = RE_ITEM.search(linha)
            if m and self.etapa_atual == "plu":
                feitos, total = int(m[1]), int(m[2])
                self.lbl_titulo.configure(text=f"Item {feitos} de {total}  ·  escolhendo o PLU")
                self.alvo_barra = (feitos - 1) / total if total else 0
            m = RE_LINHA_COUPA.search(linha)
            if m:
                atual, total = int(m[1]), int(m[2])
                c["total"] = total
                self.lbl_titulo.configure(text=f"Linha {atual} de {total}  ·  no Coupa")
                self.alvo_barra = (atual - 1) / total if total else 0
            m = RE_JA_SALVAS.search(linha)
            if m:
                c["salvas"] = int(m[1])
            if linha.strip() == "✔ salva":
                c["salvas"] += 1
                if c["total"]:
                    self.alvo_barra = c["salvas"] / c["total"]
            elif "✖ Erro em" in linha:
                c["erro"] += 1
            if "⏸ Pausado" in linha:
                self.lbl_sub.configure(text="Pausado. Pode mexer no Coupa à mão; clique em Continuar para seguir.")
            elif "▶ Continuando" in linha and self.etapa_atual in TEXTOS_ETAPA:
                self.lbl_sub.configure(text=TEXTOS_ETAPA[self.etapa_atual][1])
        self._atualizar_contadores()

    def _responder_pergunta(self, pedido):
        """Cada input() do motor vira uma janela no visual da tela."""
        spec = interpretar_pergunta(pedido["prompt"], pedido["contexto"], pedido.get("item", ""))
        pedido["resposta"] = DialogoPergunta(self, spec).resultado
        pedido["evento"].set()


# =====================================================================
#                              JANELAS
# =====================================================================
class DialogoBase(ctk.CTkToplevel):
    def __init__(self, pai, titulo, largura, altura=None):
        super().__init__(pai, fg_color=FUNDO)
        self.title(titulo)
        self.resizable(False, False)
        self.resultado = None
        self.largura, self.altura = largura, altura
        self.pai = pai
        self.transient(pai)
        # o customtkinter troca o ícone das janelinhas logo depois de abrir; reaplica o nosso
        self.after(250, lambda: aplicar_icone(self))
        self.bind("<Escape>", lambda _: self._fechar())
        self.protocol("WM_DELETE_WINDOW", self._fechar)

    def _fechar(self):
        self.destroy()

    def _posicionar(self):
        """Centraliza sobre a janela principal; sem altura fixa, usa a que o conteúdo pede."""
        self.update_idletasks()
        altura = self.altura or min(self.winfo_reqheight(), self.winfo_screenheight() - 80)
        pai = self.pai
        x = pai.winfo_rootx() + (pai.winfo_width() - self.largura) // 2
        y = pai.winfo_rooty() + max(30, (pai.winfo_height() - altura) // 3)
        self.geometry(f"{self.largura}x{altura}+{max(0, x)}+{max(0, y)}")

    def _esperar(self):
        self._posicionar()
        self.lift()
        self.after(50, self._agarrar)
        self.wait_window()

    def _agarrar(self):
        try:
            self.grab_set()
            self.focus_force()
        except Exception:
            pass


class DialogoConfirmar(DialogoBase):
    """Pergunta de sim/não no mesmo visual da tela."""
    def __init__(self, pai, titulo, texto, sim="OK", nao="Cancelar", largura=440, altura=200):
        super().__init__(pai, titulo, largura, altura)
        ctk.CTkLabel(self, text=titulo, font=fonte(17, "bold"), text_color=TEXTO,
                     anchor="w").pack(fill="x", padx=24, pady=(22, 6))
        ctk.CTkLabel(self, text=texto, font=fonte(13), text_color=SUAVE, justify="left",
                     anchor="w", wraplength=largura - 48).pack(fill="x", padx=24)
        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(side="bottom", fill="x", padx=24, pady=20)
        btn_sim = botao_primario(botoes, sim, self._sim, width=max(110, 9 * len(sim)))
        btn_sim.pack(side="right")
        if nao:
            botao_texto(botoes, nao, self.destroy, height=38, width=100).pack(side="right", padx=8)
        self.bind("<Return>", lambda _: self._sim())
        self.after(100, btn_sim.focus_set)
        self._esperar()

    def _sim(self):
        self.resultado = True
        self.destroy()


class DialogoAviso(DialogoConfirmar):
    def __init__(self, pai, titulo, texto):
        super().__init__(pai, titulo, texto, sim="Entendi", nao=None, altura=200)


class DialogoPergunta(DialogoBase):
    """A janela de uma pergunta do motor, montada a partir do que interpretar_pergunta devolveu."""
    def __init__(self, pai, spec):
        super().__init__(pai, spec["titulo"], 640)
        self.spec = spec
        self.entrada = None

        topo = ctk.CTkFrame(self, fg_color="transparent")
        topo.pack(fill="x", padx=24, pady=(18, 6))
        ctk.CTkLabel(topo, text=spec["titulo"], font=fonte(17, "bold"), text_color=TEXTO,
                     anchor="w").pack(side="left")
        if spec["cancelavel"]:
            botao_texto(topo, "Parar a automação", self._fechar, width=130).pack(side="right")
        if spec["item"]:
            cartao = Cartao(self)
            cartao.pack(fill="x", padx=24, pady=(0, 8))
            ctk.CTkLabel(cartao, text=spec["item"], font=fonte(12, "bold"), text_color=TEXTO, anchor="w",
                         justify="left", wraplength=560).pack(fill="x", padx=14, pady=10)
        if spec["texto"]:
            ctk.CTkLabel(self, text=spec["texto"], font=fonte(13), text_color=SUAVE, anchor="w",
                         justify="left", wraplength=590).pack(fill="x", padx=24)

        detalhes = [l for l in spec["detalhes"] if l.strip()]
        if detalhes:
            altura = min(300, 18 * len(detalhes) + 20)
            caixa = ctk.CTkTextbox(self, height=altura, corner_radius=10, border_width=1, border_color=BORDA,
                                   fg_color=CARTAO, text_color="#374151", font=fonte_mono(11), wrap="none")
            preparar_tags(caixa)
            colorir(caixa, "\n".join(detalhes))
            caixa.configure(state="disabled")
            caixa.pack(fill="x", padx=24, pady=(10, 0))

        for chave, rotulo in spec["lista"]:          # ex.: centros de custo da loja
            botao_secundario(self, rotulo, lambda k=chave: self._responder(k), anchor="w",
                             height=36).pack(fill="x", padx=24, pady=(8, 0))

        if spec["campo"]:
            bloco = ctk.CTkFrame(self, fg_color="transparent")
            bloco.pack(fill="x", padx=24, pady=(12, 0))
            if spec["dica_campo"]:
                ctk.CTkLabel(bloco, text=spec["dica_campo"], font=fonte(12), text_color=SUAVE,
                             anchor="w").pack(anchor="w")
            linha = ctk.CTkFrame(bloco, fg_color="transparent")
            linha.pack(fill="x")
            self.entrada = ctk.CTkEntry(linha, height=36, corner_radius=8, font=fonte(13))
            if spec["valor_campo"]:
                self.entrada.insert(0, spec["valor_campo"])
            self.entrada.pack(side="left", fill="x", expand=True)
            if not any(chave == "__campo__" for chave, _, _ in spec["opcoes"]):
                # campo opcional ao lado de outras opções (ex.: digitar outro PLU): botão próprio
                botao_secundario(linha, "Usar este", lambda: self._responder("__campo__"), width=100,
                                 height=36).pack(side="left", padx=(8, 0))
            else:
                self.after(150, self.entrada.focus_set)

        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(fill="x", padx=24, pady=20)
        self.primeiro = None
        # o primeiro da lista fica na ponta direita (é o que o Enter aciona);
        # as saídas discretas (pular, cancelar) ficam do lado esquerdo
        for chave, rotulo, estilo in spec["opcoes"]:
            largura = max(100, 8 * len(rotulo) + 30)
            b = BOTOES[estilo](botoes, rotulo, lambda k=chave: self._responder(k), width=largura)
            if estilo == "texto":
                b.pack(side="left")
            else:
                b.pack(side="right", padx=(8, 0))
            if self.primeiro is None:
                self.primeiro = chave

        self.bind("<Return>", lambda _: self._enter())
        self._esperar()

    def _enter(self):
        if self.entrada is not None and self.entrada.get().strip():
            self._responder("__campo__")
        elif self.primeiro is not None:
            self._responder(self.primeiro)

    def _responder(self, chave):
        if chave == "__campo__":
            valor = self.entrada.get().strip() if self.entrada is not None else ""
            obrigatorio = self.spec["campo_obrigatorio"] or not any(
                k == "__campo__" for k, _, _ in self.spec["opcoes"])
            if obrigatorio and not valor:
                self.entrada.configure(border_color=VERMELHO)
                return
            if valor == self.spec["valor_campo"]:
                valor = ""                       # igual à sugestão: o motor entende "manter"
            self.resultado = valor
        else:
            self.resultado = chave
        self.destroy()

    def _fechar(self):
        if not self.spec["cancelavel"]:
            return
        if DialogoConfirmar(self, "Parar a automação?", "Ela para aqui. Se a requisição já estiver no Coupa, "
                            "o progresso fica salvo para continuar depois.", sim="Parar", nao="Voltar").resultado:
            self.resultado = None
            self.destroy()


class DialogoColarTexto(DialogoBase):
    """Texto copiado do PDF da nota (Ctrl+A, Ctrl+C) ou o conteúdo do XML."""
    def __init__(self, pai):
        super().__init__(pai, "Colar a nota", 640, 520)
        ctk.CTkLabel(self, text="Cole o texto da nota", font=fonte(17, "bold"), text_color=TEXTO,
                     anchor="w").pack(fill="x", padx=24, pady=(22, 2))
        ctk.CTkLabel(self, text="Abra o PDF, aperte Ctrl+A e Ctrl+C, e cole aqui com Ctrl+V. "
                                "O conteúdo do XML também serve.", font=fonte(12), text_color=SUAVE,
                     anchor="w", justify="left", wraplength=590).pack(fill="x", padx=24)
        self.caixa = ctk.CTkTextbox(self, corner_radius=10, border_width=1, border_color=BORDA, fg_color=CARTAO,
                                    font=fonte_mono(11), wrap="none")
        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(side="bottom", fill="x", padx=24, pady=18)
        self.caixa.pack(fill="both", expand=True, padx=24, pady=(10, 0))
        botao_primario(botoes, "Usar este texto", self._ok, width=150).pack(side="right")
        botao_texto(botoes, "Cancelar", self.destroy, height=38, width=90).pack(side="right", padx=8)
        botao_secundario(botoes, "Colar", self._colar, width=90).pack(side="left")
        self.after(150, self.caixa.focus_set)
        self._esperar()

    def _colar(self):
        try:
            self.caixa.insert("end", self.clipboard_get())
        except Exception:
            pass

    def _ok(self):
        texto = self.caixa.get("1.0", "end").strip()
        if texto:
            self.resultado = texto
        self.destroy()


class DialogoConfiguracoes(DialogoBase):
    """Configurações separadas em três partes: Coupa, Arquivos e PLUs."""
    def __init__(self, pai, cfg, aviso=""):
        super().__init__(pai, "Configurações", 620, 560)
        self.cfg = cfg
        self.campos = {}
        ctk.CTkLabel(self, text="Configurações", font=fonte(17, "bold"),
                     text_color=TEXTO).pack(anchor="w", padx=24, pady=(20, 0))
        if aviso:
            ctk.CTkLabel(self, text=aviso, font=fonte(12), text_color=AMARELO, anchor="w", justify="left",
                         wraplength=570).pack(fill="x", padx=24, pady=(2, 0))

        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(side="bottom", fill="x", padx=24, pady=16)
        botao_primario(botoes, "Salvar", self._salvar, width=110).pack(side="right")
        botao_texto(botoes, "Cancelar", self.destroy, height=38, width=90).pack(side="right", padx=8)

        abas = ctk.CTkTabview(self, fg_color=CARTAO, segmented_button_selected_color=AZUL,
                              segmented_button_selected_hover_color=AZUL_ESCURO,
                              segmented_button_unselected_color="#A3AEBD",
                              segmented_button_unselected_hover_color="#8E9AAB",
                              segmented_button_fg_color="#A3AEBD", text_color="#FFFFFF",
                              border_width=1, border_color=BORDA, corner_radius=12)
        abas.pack(fill="both", expand=True, padx=24, pady=(10, 0))

        coupa = abas.add("Coupa")
        self._campo(coupa, "url_coupa", "Endereço do Coupa", "Página inicial do Coupa (a que abre depois do login).")
        self._campo(coupa, "cod_empresa", "Código da empresa",
                    "O que é pesquisado na caixa da empresa, antes do centro de custo de cada linha.")
        self._campo(coupa, "cnpj_raiz", "Raiz do CNPJ da empresa",
                    "8 primeiros dígitos. Garante que o CNPJ da empresa nunca seja tomado como fornecedor.")

        arquivos = abas.add("Arquivos")
        self._campo(arquivos, "planilha", "Planilha da macro", "Abas Linhas, PLUs, De-Para, Confiáveis e Bloqueados.",
                    escolher=("arquivo", [("Excel", "*.xlsx *.xlsm")]))
        self._campo(arquivos, "regioes", "Planilha de regiões",
                    "CNPJ e centro de custo das lojas (.xlsb). Pode ser o arquivo ou a pasta onde ele fica.",
                    escolher=("arquivo", [("Excel binário", "*.xlsb"), ("Todos", "*.*")]))
        self._campo(arquivos, "perfis_json", "Perfis do cabeçalho", "Arquivo perfis.json com os perfis prontos.",
                    escolher=("arquivo", [("JSON", "*.json")]))

        plus = abas.add("PLUs")
        self.sw_verificar = ctk.CTkSwitch(plus, text="Conferir cada PLU no Coupa antes de usar", font=fonte(13),
                                          text_color=TEXTO, progress_color=AZUL)
        if cfg.get("verificar_no_coupa", PADRAO_VERIFICAR):
            self.sw_verificar.select()
        self.sw_verificar.pack(anchor="w", padx=12, pady=(14, 0))
        ctk.CTkLabel(plus, text="Sem fornecedor, sem valor e com o centro de custo exigido. Desligado, a "
                                "automação pergunta se pode usar.", font=fonte(11), text_color=SUAVE, anchor="w",
                     justify="left", wraplength=520).pack(fill="x", padx=12)
        self._campo(plus, "cc_exigido", "Centro de custo exigido", "Que o PLU precisa ter liberado (vazio = não exige).")
        self._campo(plus, "plu_generico", "PLU genérico", "Oferecido por último, quando nenhuma sugestão serve "
                                                         "(vazio = não oferecer).")
        if aviso and ("planilha" in aviso or "regiões" in aviso):
            abas.set("Arquivos")
        self._esperar()

    def _campo(self, aba, chave, rotulo, dica, escolher=None):
        bloco = ctk.CTkFrame(aba, fg_color="transparent")
        bloco.pack(fill="x", padx=12, pady=(12, 0))
        ctk.CTkLabel(bloco, text=rotulo, font=fonte(12, "bold"), text_color=TEXTO, anchor="w").pack(anchor="w")
        ctk.CTkLabel(bloco, text=dica, font=fonte(11), text_color=SUAVE, anchor="w", justify="left",
                     wraplength=520).pack(anchor="w")
        linha = ctk.CTkFrame(bloco, fg_color="transparent")
        linha.pack(fill="x", pady=(4, 0))
        entrada = ctk.CTkEntry(linha, height=32, corner_radius=8)
        entrada.insert(0, valor_config(self.cfg, chave))
        entrada.pack(side="left", fill="x", expand=True)
        if escolher:
            _, tipos = escolher

            def procurar(e=entrada, t=tipos):
                atual = e.get().strip()
                inicial = os.path.dirname(atual) if atual else None
                caminho = filedialog.askopenfilename(parent=self, initialdir=inicial,
                                                     filetypes=t + [("Todos", "*.*")])
                if caminho:
                    e.delete(0, "end")
                    e.insert(0, os.path.normpath(caminho))
            botao_secundario(linha, "Escolher", procurar, width=90, height=32).pack(side="left", padx=(8, 0))
        self.campos[chave] = entrada

    def _salvar(self):
        dados = {chave: e.get().strip() for chave, e in self.campos.items()}
        # guarda só o que difere do padrão (.env): o padrão da equipe pode mudar numa atualização
        dados = {k: (v if v != PADROES.get(k, "") else "") for k, v in dados.items()}
        dados["verificar_no_coupa"] = bool(self.sw_verificar.get())
        self.resultado = dados
        self.destroy()


if __name__ == "__main__":
    if sys.platform == "win32":
        try:   # ícone próprio na barra de tarefas (em vez do ícone do Python)
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Automacoes.GeracaoPedidos")
        except Exception:
            pass
    App().mainloop()
