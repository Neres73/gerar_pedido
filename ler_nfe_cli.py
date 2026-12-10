"""
Leitor de NF-e (material) do Geração de Pedidos, para a Correção de Pedidos usar nas correções de material.

    python ler_nfe_cli.py ler saida.json nota1.pdf nota2.xml ...
        Para cada arquivo: itens da nota (XML ou texto/OCR da DANFE), CNPJ do emitente e da loja, centros de
        custo da loja (planilha de regiões) e, para cada item, os PLUs que a Geração usaria: os automáticos
        (De-Para do fornecedor e Confiáveis, na mesma ordem da Geração) e as sugestões (parecidos, por preço).
        Grava {arquivo: {...}} em saida.json.

    python ler_nfe_cli.py aprender entrada.json
        Grava na planilha da Geração (De-Para e Confiáveis) os PLUs escolhidos na Correção. Se a planilha estiver
        aberta no Excel, fica no aprendizado pendente e entra na próxima execução da Geração.

Usa as mesmas funções e a mesma planilha (CAMINHO_PLANILHA do .env) da Geração: nada é copiado.
"""
import builtins
import json
import os
import re
import sys
from pathlib import Path

PASTA = Path(__file__).resolve().parent
os.chdir(PASTA)
sys.path.insert(0, str(PASTA))
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass
builtins.input = lambda *_a, **_k: ""        # rodando sem tela: nenhuma pergunta pode travar o processo

import main as m  # noqa: E402

MAX_SUGESTOES = 8


def _texto_da_nota(arq: Path):
    """("xml", bytes) | ("texto", texto) | ("falha", motivo); e se foi lido por OCR."""
    if arq.suffix.lower() == ".xml":
        return "xml", arq.read_bytes(), False
    texto, motivo = m.extrair_texto_pdf(arq)
    ocr = False
    if not texto:
        texto, motivo_ocr = m.ocr_arquivo(arq)
        ocr = True
        if not texto:
            return "falha", motivo_ocr or motivo or "não consegui ler a nota", ocr
    if m.eh_xml_nfe(texto):
        return "xml", texto, ocr
    xml = m.achar_xml_na_pasta(m.chave_do_texto(texto))
    if xml:
        return "xml", xml.read_bytes(), ocr
    return "texto", texto, ocr


# Leitura reserva da tabela de produtos da DANFE, ancorada no que todo item tem na mesma ordem:
# NCM (8 dígitos) · CST/CSOSN · CFOP · unidade · quantidade · valor unitário · valor total.
# Serve para os layouts que o leitor da Geração não pega: código do produto com letras (C55, CLAPR000102),
# quantidade sem casas decimais ("3"), descrição quebrada em várias linhas antes da linha dos números.
_NUM = r"\d{1,3}(?:\.\d{3})*(?:,\d+)?|\d+(?:,\d+)?"
RE_ITEM_RESERVA = re.compile(
    rf"(?<![\d.,])(?P<ncm>\d{{8}})\s+(?P<cst>\d{{3,4}})\s+(?P<cfop>[1-7]\d{{3}})\s+(?P<un>[A-Za-z]{{1,6}}\.?)\s+"
    rf"(?P<qtd>{_NUM})\s+(?P<unit>{_NUM})\s+(?P<total>\d{{1,3}}(?:\.\d{{3}})*,\d{{2}})(?!\d)")
_CABECALHO = re.compile(r"DESCRI.{0,40}(PRODUTO|PROD)|C[ÓO]D(IGO|\.)?\s*PROD", re.I)
_FIM = re.compile(r"DADOS ADICIONAIS|C[ÁA]LCULO DO ISSQN|INFORMA[ÇC][ÕO]ES COMPLEMENTARES|RESERVADO AO FISCO", re.I)


def _num(texto):
    return float(texto.replace(".", "").replace(",", "."))


def itens_reserva(texto):
    """Itens da DANFE pela leitura reserva: [{"cod", "desc", "un", "qtd", "unit", "total"}]."""
    itens, buffer, ativo = [], [], False
    for bruta in texto.replace("\r", "").split("\n"):
        linha = re.sub(r"^[-\s]+", "", bruta).strip()
        if not linha or re.fullmatch(r"[-\s]+", linha):
            continue
        if _CABECALHO.search(linha) and "NCM" in linha.upper():
            ativo, buffer = True, []
            continue
        if not ativo:
            continue
        achado = RE_ITEM_RESERVA.search(linha)
        if not achado:
            if _FIM.search(linha):
                ativo, buffer = False, []
            elif len(buffer) < 6:
                buffer.append(linha)
            continue
        descricao = " ".join(buffer + [linha[:achado.start()]]).strip()
        buffer = []
        qtd, unit, total = _num(achado["qtd"]), _num(achado["unit"]), _num(achado["total"])
        if not total or (qtd and unit and abs(qtd * unit - total) > max(0.05, total * 0.01)):
            continue                                  # números não fecham: não é linha de item
        cod, _, resto = descricao.partition(" ")
        itens.append({"cod": cod.strip() or str(len(itens) + 1), "desc": " ".join(resto.split()) or descricao,
                      "un": achado["un"].rstrip(".").upper(), "qtd": qtd or 1.0, "unit": unit, "total": total})
    return itens


# Leitura pela posição na página (pypdf, modo layout): cada item fica numa linha, com as colunas na ordem visual
# da DANFE (código, descrição, NCM, CST/CSOSN, CFOP, unidade, quantidade, unitário, [desconto], total...). Funciona
# nos layouts em que o texto "corrido" sai com as colunas embaralhadas.
RE_ANCORA = re.compile(r"(?<![\d.,/])(?P<ncm>\d{8})\s+(?P<cst>\d\s*/\s*\d{2,3}|\d{3,4})\s+(?P<cfop>[1-7]\.?\d{3})\s*"
                       r"(?P<un>[A-Za-z]{1,6}\.?)\s+(?P<resto>\d.*)$")
# layout em que o emissor cola as colunas: "8536.41.00CONTATOR ALBRIGHT SW180-3271005102UN   3,00  378,04  1.134,12"
RE_ANCORA_COLADA = re.compile(r"(?P<ncm>\d{4}\.\d{2}\.\d{2})(?P<desc>.*?)(?P<cst>\d{3})(?P<cfop>[1-7]\d{3})\s*"
                              r"(?P<un>[A-Za-z]{1,6})\s+(?P<resto>\d.*)$")
RE_NUMERO = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:,\d+)?")


def texto_layout(arq):
    try:
        from pypdf import PdfReader
        return "\n".join((pg.extract_text(extraction_mode="layout") or "") for pg in PdfReader(str(arq)).pages)
    except Exception:  # noqa: BLE001 - PDF sem texto, versão antiga do pypdf...
        return ""


def _numeros_do_item(resto):
    """(qtd, unitário, total) dos números depois da unidade: qtd · unitário · [desconto] · total."""
    nums = [_num(x) for x in RE_NUMERO.findall(resto)[:5]]
    if len(nums) < 3:
        return None
    qtd, unit = nums[0], nums[1]
    alvo = qtd * unit
    tolerancia = max(0.05, alvo * 0.01)
    if abs(nums[2] - alvo) <= tolerancia:
        return qtd, unit, nums[2]
    if len(nums) >= 4 and abs(nums[3] - (alvo - nums[2])) <= tolerancia:   # coluna de desconto no meio
        return qtd, unit, nums[3]
    return None


def itens_layout(texto):
    itens, ativo = [], False
    for linha in texto.replace("\r", "").split("\n"):
        if not linha.strip():
            continue
        if "NCM" in linha.upper() and re.search(r"DESCRI|C[ÓO]D", linha, re.I):
            ativo = True
            continue
        if not ativo:
            continue
        achado = RE_ANCORA.search(linha) or RE_ANCORA_COLADA.search(linha)
        if not achado:
            if _FIM.search(linha):
                ativo = False
            elif itens and linha.startswith(" ") and not RE_NUMERO.search(linha.strip()[:3]):
                itens[-1]["desc"] = (itens[-1]["desc"] + " " + linha.strip())[:200]   # descrição em 2 linhas
            continue
        numeros = _numeros_do_item(achado["resto"])
        if not numeros:
            continue
        qtd, unit, total = numeros
        partes = [x for x in re.split(r"\s{2,}", linha[:achado.start()].strip()) if x]
        cod, desc = (partes[0], " ".join(partes[1:])) if len(partes) >= 2 else ("", " ".join(partes))
        if achado.re is RE_ANCORA_COLADA:                  # a descrição veio colada depois do NCM
            cod, desc = (cod or desc), achado["desc"]
        itens.append({"cod": cod or str(len(itens) + 1), "desc": desc.strip(), "un": achado["un"].rstrip(".").upper(),
                      "qtd": qtd or 1.0, "unit": unit, "total": round(total, 2)})
    return itens


def _itens_do_texto(texto, avisos, layout=""):
    """Mesma leitura da Geração (ler_nota_completa), sem perguntas: o que pediria confirmação vira aviso.
    Se ela não achar os itens (ou a soma não fechar com o total dos produtos), tenta a leitura reserva."""
    itens, suspeitos = m.ler_itens_nota(texto)
    produtos = m.total_produtos_da_nota(texto)
    if produtos is None and layout:
        produtos = m.total_produtos_da_nota(layout)       # rótulos e valores em colunas: o layout acha
    soma = round(sum(i["total"] for i in itens), 2)
    if not itens or (produtos is not None and abs(produtos - soma) >= 0.01):
        # leituras alternativas: fica a que fecha com o total dos produtos (ou, sem total, a que achou mais itens)
        for alternativa in (itens_layout(layout) if layout else [], itens_reserva(texto)):
            soma_alt = round(sum(i["total"] for i in alternativa), 2)
            if alternativa and (produtos is None and len(alternativa) > len(itens) or
                                produtos is not None and abs(produtos - soma_alt) < abs(produtos - soma)):
                itens, suspeitos, soma = alternativa, [], soma_alt
    for s in suspeitos[:5]:
        avisos.append(f"Linha que parece item mas não foi lida: {s[:120]}")
    for i in itens:
        i["vprod"] = i["total"]
        i["acrescimos"] = 0.0
    if produtos is not None and abs(produtos - soma) >= 0.01:
        avisos.append(f"Soma dos itens lidos R$ {m.br(soma)} diferente do total dos produtos R$ {m.br(produtos)}: "
                      "algum item não foi lido certo")
    geral = m.total_geral_da_nota(texto)
    if geral is None and layout:
        geral = m.total_geral_da_nota(layout)
    if geral is not None and geral - soma >= 0.01 and (produtos is None or abs(produtos - soma) < 0.01):
        m.ratear_ate(itens, geral)            # ST/frete/IPI/outros: rateados entre as linhas, como na Geração
    return itens, {"produtos": produtos, "nota": geral}


def ler(arq, lojas, contexto):
    arq = Path(arq)
    r = {"arquivo": str(arq), "ocr": False, "avisos": []}
    tipo, conteudo, ocr = _texto_da_nota(arq)
    r["ocr"] = ocr
    if tipo == "falha":
        r["erro"] = conteudo
        return r
    if tipo == "xml":
        try:
            itens, emit, dest, chave, totais = m.ler_nota_xml(conteudo)
        except ValueError as erro:
            r["erro"] = f"XML: {erro}"
            return r
        r["origem"] = "xml"
    else:
        if m.eh_nfse(conteudo):
            r["tipo"] = "nfse"
            return r
        itens, totais = _itens_do_texto(conteudo, r["avisos"], "" if ocr else texto_layout(arq))
        emit, dest = m.cnpjs_da_nota(conteudo, lojas)
        chave = m.chave_do_texto(conteudo)
        r["origem"] = "ocr" if ocr else "pdf"
    r["tipo"] = "nfe"
    if not itens:
        r["erro"] = "nenhum item reconhecido na nota"
        return r
    dest = dest if dest in lojas else (dest or "")
    r.update(prestador=emit or "", tomador=dest or "", chave=chave or "",
             ccs=[list(x) for x in lojas.get(dest, [])] if dest else [],
             totais={k: v for k, v in (totais or {}).items() if v is not None})
    r["itens"] = [_com_plus(i, emit or "", contexto) for i in itens]
    return r


def _info(plus, plu, confiaveis, origem):
    d = plus.get(plu) or {}
    return {"plu": plu, "desc": d.get("desc", ""), "um": d.get("um", ""), "pedidos": d.get("pedidos"),
            "preco": d.get("preco"), "confiavel": plu in confiaveis, "origem": origem}


def _com_plus(item, cnpj, c):
    """Os PLUs do item na ordem da Geração (escolher_plu): primeiro os que ela usaria sem perguntar."""
    plus, conf, bloq = c["plus"], c["confiaveis"], c["bloqueados"]
    generico = m.PLU_GENERICO
    anterior = c["de_para"].get((cnpj, item["cod"]))
    if anterior in bloq:
        anterior = None
    parecidos = [p for p in c["sugeridor"].sugerir(item["desc"], MAX_SUGESTOES + len(bloq))
                 if p not in (anterior, generico) and p not in bloq][:MAX_SUGESTOES]
    parecidos = m.por_preco(plus, parecidos)
    outros_conf = m.por_preco(plus, [p for p in conf if p not in bloq and p not in parecidos
                                     and p not in (anterior, generico)])
    automaticos = [anterior] if anterior else []          # já usado para este código deste fornecedor
    if m.AUTO_CONFIAVEL:
        ordem = parecidos + ([] if m.CONFIAVEL_SO_PARECIDOS else outros_conf)
        automaticos += [p for p in ordem if p in conf and p not in automaticos]
    sugestoes = ([_info(plus, anterior, conf, "De-Para deste fornecedor")] if anterior else [])
    sugestoes += [_info(plus, p, conf, "parecido com o item") for p in parecidos]
    faltam = MAX_SUGESTOES - len(parecidos)
    if faltam > 0:
        excluir = set(parecidos) | set(bloq) | {anterior, generico}
        sugestoes += [_info(plus, p, conf, "valor baixo, sem relação com o item")
                      for p in c["sugeridor"].baratos(excluir, faltam)]
    if generico and generico not in bloq:
        sugestoes.append(_info(plus, generico, conf, "genérico"))
    return {"cod": item["cod"], "desc": item["desc"], "un": item.get("un", ""), "qtd": item.get("qtd", 1),
            "total": item["total"], "vprod": item.get("vprod", item["total"]),
            "de_para": anterior or "", "automaticos": automaticos, "sugestoes": sugestoes}


def contexto_plus():
    wb = m.load_workbook(m.CAMINHO_PLANILHA, data_only=True, read_only=False)
    plus = m.carregar_plus(wb)
    return {"plus": plus, "sugeridor": m.Sugeridor(plus), "de_para": m.carregar_de_para(wb),
            "confiaveis": m.carregar_confiaveis(wb), "bloqueados": m.carregar_bloqueados(wb)}


def principal_ler(saida, arquivos):
    resultado, avisos = {}, []
    try:
        lojas = m.carregar_lojas()
    except Exception as erro:  # noqa: BLE001
        lojas = {}
        avisos.append(f"planilha de regiões da Geração não lida: {erro}")
    try:
        contexto = contexto_plus()
    except Exception as erro:  # noqa: BLE001
        saida.write_text(json.dumps({"_erro": f"Planilha de PLUs da Geração não lida ({m.CAMINHO_PLANILHA}): "
                                               f"{erro}"}, ensure_ascii=False), encoding="utf-8")
        return
    for arq in arquivos:
        try:
            resultado[arq] = ler(arq, lojas, contexto)
        except Exception as erro:  # noqa: BLE001
            resultado[arq] = {"arquivo": arq, "erro": f"{type(erro).__name__}: {erro}"}
        if avisos:
            resultado[arq].setdefault("avisos", []).extend(avisos)
    saida.write_text(json.dumps(resultado, ensure_ascii=False, default=str), encoding="utf-8")


def principal_aprender(entrada):
    """entrada: {"de_para": [[cnpj, cod, desc, plu], ...], "confiaveis": [plu, ...]}"""
    dados = json.loads(Path(entrada).read_text(encoding="utf-8"))
    de_para = [list(x) for x in dados.get("de_para", [])]
    conf = [str(p) for p in dados.get("confiaveis", [])]
    try:
        plus = m.carregar_plus(m.load_workbook(m.CAMINHO_PLANILHA, data_only=True))
    except Exception:  # noqa: BLE001
        plus = {}
    m.salvar_aprendizado(de_para, conf, plus, {})


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "ler":
        principal_ler(Path(sys.argv[2]), sys.argv[3:])
    elif len(sys.argv) == 3 and sys.argv[1] == "aprender":
        principal_aprender(sys.argv[2])
    else:
        print(__doc__)
        sys.exit(2)
