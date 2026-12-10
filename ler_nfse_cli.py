"""
Leitor de NFS-e do Geração de Pedidos, para outros programas usarem (ex.: Correção de Pedidos).

    python ler_nfse_cli.py saida.json nota1.pdf nota2.pdf ...

Para cada arquivo: texto do PDF (se for imagem, OCR do Windows, o mesmo da Geração) -> CNPJ do prestador
(fornecedor), CNPJ da empresa (tomador) e os centros de custo desse CNPJ na planilha de regiões.
Grava um JSON {arquivo: {...}} em saida.json.
"""
import json
import os
import sys
from pathlib import Path

PASTA = Path(__file__).resolve().parent
os.chdir(PASTA)
sys.path.insert(0, str(PASTA))

import main as m  # noqa: E402


def cnpjs_validos(texto):
    vistos = []
    for achado in m.RE_CNPJ_OCR.finditer(texto):
        d = m.so_digitos(achado.group())
        if len(d) == 14 and m.cnpj_valido(d) and d not in vistos:
            vistos.append(d)
    return vistos


def ler(arq, lojas):
    arq = Path(arq)
    r = {"arquivo": str(arq), "ocr": False}
    texto, motivo = m.extrair_texto_pdf(arq)
    if not texto:
        texto, motivo_ocr = m.ocr_arquivo(arq)
        r["ocr"] = True
        if not texto:
            r["erro"] = motivo_ocr or motivo or "não consegui ler a nota"
            return r
    nf = m.ler_nfse(texto, lojas)
    tomador = nf.get("loja") or ""
    r.update(prestador=nf.get("prestador") or "", tomador=tomador, total=nf.get("total"),
             numero=nf.get("numero") or "", pedido=nf.get("pedido") or "",
             ccs=[list(x) for x in lojas.get(tomador, [])] if tomador else [],
             cnpjs=cnpjs_validos(texto), texto=texto[:20000])
    return r


def principal():
    saida = Path(sys.argv[1])
    try:
        lojas = m.carregar_lojas()
    except Exception as erro:  # noqa: BLE001
        lojas = {}
        aviso = f"planilha de regiões da Geração não lida: {erro}"
    else:
        aviso = ""
    resultado = {}
    for arq in sys.argv[2:]:
        try:
            resultado[arq] = ler(arq, lojas)
        except Exception as erro:  # noqa: BLE001
            resultado[arq] = {"arquivo": arq, "erro": f"{type(erro).__name__}: {erro}"}
        if aviso:
            resultado[arq]["aviso"] = aviso
    saida.write_text(json.dumps(resultado, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    principal()
