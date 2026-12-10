"""Testes da leitura da nota (rodam sem Coupa). Rodar antes de cada atualização: python -m pytest testes -q"""
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

import main as m  # noqa: E402


def test_total_cortado_pelo_ocr_vem_de_qtd_vezes_unitario():
    assert m._total_ocr("1.845,1", 6, 307.52) == (1845.12, True)
    assert m._total_ocr("77", 2, 38.8) == (77.6, True)
    assert m._total_ocr("1.845", 6, 307.52) == (1845.12, True)
    assert m._total_ocr("700,00", 3, 232.71)[1] is False
