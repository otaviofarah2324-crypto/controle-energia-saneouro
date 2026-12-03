"""Testes com os PDFs reais Alupar/ACE (Relatorio.pdf, Fatura.pdf, DANFE.pdf) e CEMIG."""

import os
from rg.extract import processar_arquivo_pdf


def test_alupar_ace_reais():
    for fn, esperado_val in [
        ("Relatorio.pdf", 7013.90),
        ("Fatura.pdf", 7013.76),
        ("DANFE.pdf", 7013.76),
    ]:
        if not os.path.exists(fn):
            continue
        with open(fn, "rb") as f:
            linhas = processar_arquivo_pdf(f.read(), fn)
        assert len(linhas) == 1, f"{fn}: esperado 1 linha, veio {len(linhas)}"
        reg = linhas[0]
        print(fn, "->", reg["status"], "|", reg["concessionaria"], "|", reg["unidade"], "|", reg["referencia"], "| Venc:", reg["vencimento"], "| End:", reg["endereco"], "| R$:", reg["valor_total"], "| kWh:", reg["kwh_injetado"])
        assert reg["concessionaria"] == "ALUPAR / ACE"
        assert reg["uc"] == "3010960217"
        assert reg["unidade"] == "Sistema Produtor - Caixa 3"
        assert reg["referencia"] == "OUT/2026"
        assert reg["valor_total"] == esperado_val
        assert reg["valor_injetado"] == esperado_val
        assert reg["kwh_medido"] is None
        assert reg["kwh_cativo"] is None
        assert reg["kwh_injetado"] is None
        assert reg["status"] == "OK"


if __name__ == "__main__":
    test_alupar_ace_reais()
    print("TODOS OS TESTES PASSARAM!")
