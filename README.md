# Controle de Energia SANEOURO — Leitor em Lote (Streamlit)

Aplicação web em Python/Streamlit para leitura em lote de faturas de energia (PDF e ZIP) de múltiplos meses simultaneamente e geração de planilha Excel consolidada.

## Recursos Integrados
- **Base de UCs completa:** 46 UCs antigas (`30...` de `ucs antigas.xlsx`) + UCs atuais CEMIG já embutidas em `rg/config.py`, além de upload opcional de planilha auxiliar.
- **ALUPAR / ACE Comercializadora:** Reconhecimento automático de Fatura (`ALUP`), `DANFE` NF-e e Relatório de Faturamento, preenchendo **somente o valor (R$)** e mantendo os campos de **kWh** em branco.
- **CEMIG (Grupo B e Grupo A):** Leitura de consumo cativo, demanda/disponibilidade e criação automática da linha de **Energia Injetada** quando houver GD/SCEE.
- **Extração em 4 camadas:** `pypdf` -> `pdfplumber` -> `pdfminer.six` -> OCR (`pypdfium2` + `rapidocr-onnxruntime`).

## Instalação e Execução Rápida (Windows)
1. Extraia o conteúdo deste ZIP diretamente na pasta do projeto (`C:\Users\otavi\Downloads\pasta`).
2. Abra o PowerShell nessa pasta e execute:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\instalar.ps1
   ```
3. Para abrir localmente:
   ```powershell
   streamlit run app.py
   ```
