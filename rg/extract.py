"""Extração resiliente em lote de faturas de energia (CEMIG Grupo B/A, ALUPAR/ACE, NETZ, COMERC/Vagalume).

Regras principais:
- Lançamento simultâneo de contas de meses diferentes (sem fallback obrigatório de mês).
- Contas ALUPAR / ACE: reconhecem Fatura (ALUP), DANFE (ACE Comercializadora) e Relatório de Faturamento,
  usam a base integrada de UCs antigas (30...) + atuais, e preenchem SOMENTE VALOR (kWh permanece em branco).
- Contas CEMIG: extraem consumo cativo, demanda/disponibilidade e criam automaticamente a linha adicional
  de Energia Injetada quando detectada GD/SCEE/injeção.
- Extração multi-camada (pypdf -> pdfplumber -> pdfminer -> OCR via pypdfium2 + rapidocr) para PDFs escaneados.
"""

import io
import os
import re
import zipfile
from typing import Any, Callable, Dict, List, Optional

import openpyxl
from pypdf import PdfReader

from .config import MESES_NUM, MESES_PT, UC_PARA_UNIDADE


def carregar_mapa_ucs_extra(excel_bytes: Optional[bytes]) -> Dict[str, str]:
    """Lê uma planilha auxiliar de UCs (ex: ucs antigas.xlsx) e devolve dicionário {uc_digitos: nome_unidade}."""
    if not excel_bytes:
        return {}
    mapa: Dict[str, str] = {}
    try:
        wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
        ws = wb.active
        for r in range(1, ws.max_row + 1):
            nome_raw = ws.cell(r, 1).value
            uc_raw = ws.cell(r, 2).value
            if not nome_raw or uc_raw is None:
                continue
            uc_digits = re.sub(r"\D", "", str(uc_raw))
            if not uc_digits or uc_digits == "0":
                continue
            nome_limpo = re.sub(r"^SNO_", "", str(nome_raw).strip())
            nome_limpo = re.sub(r"\s{2,}", " ", nome_limpo).strip()
            mapa[uc_digits] = nome_limpo
    except Exception:
        pass
    return mapa


def parse_brl_number(val_str: str) -> Optional[float]:
    """Converte números em formato BR (1.234,56) ou misto/US (597.05) para float; retorna None se inválido."""
    if val_str is None:
        return None
    s = re.sub(r"[^\d,.-]", "", str(val_str).strip())
    if not s or s in {"-", ".", ","}:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def normalizar_data_ddmmyyyy(data_str: Optional[str]) -> Optional[str]:
    """Normaliza DD/MM/YY ou DD/MM/YYYY para DD/MM/YYYY."""
    if not data_str:
        return None
    m = re.search(r"(\d{2})/(\d{2})/(\d{2,4})", data_str)
    if not m:
        return None
    dia, mes, ano = m.group(1), m.group(2), m.group(3)
    if len(ano) == 2:
        ano = "20" + ano
    return f"{dia}/{mes}/{ano}"


def mes_anterior(mes: int, ano: int) -> str:
    """Retorna MMM/YYYY correspondente ao mês imediatamente anterior a (mes, ano)."""
    if mes <= 1:
        return f"DEZ/{ano - 1}"
    return f"{MESES_PT.get(mes - 1, 'JAN')}/{ano}"


def extrair_referencia_individual(
    texto: str, nome_arquivo: str = "", modo_alupar: bool = False
) -> Optional[str]:
    """Extrai o mês/ano de referência (ex: OUT/2026) exclusivamente da própria fatura ou nome do arquivo."""
    if texto:
        # 1. Padrão explícito com mês e ano ("Referente a NOV/2026", "out-2026", "Mês: out-2026", "10/2026")
        m = re.search(
            r"(?:Referente\s+a|M[êe]s\s+(?:de\s+)?Refer[êe]ncia|Compet[êe]ncia|M[êe]s\s*:?|Ref\.?\s*:?)\s*"
            r"(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ|"
            r"Janeiro|Fevereiro|Mar[çc]o|Abril|Maio|Junho|Julho|Agosto|Setembro|Outubro|Novembro|Dezembro)"
            r"[\s/_-]*(20\d{2}|\d{2})\b",
            texto,
            re.IGNORECASE,
        )
        if m:
            mes_raw = m.group(1).upper()
            ano_raw = m.group(2)
            if len(ano_raw) == 2:
                ano_raw = "20" + ano_raw
            mes_num = MESES_NUM.get(mes_raw) or MESES_NUM.get(mes_raw[:3])
            if mes_num:
                return f"{MESES_PT[mes_num]}/{ano_raw}"

        # Padrão livre MMM/YYYY ou MMM-YYYY em qualquer linha (ex: "out-2026" no cabeçalho do Relatório ACE)
        m_livre = re.search(
            r"\b(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ|"
            r"Janeiro|Fevereiro|Mar[çc]o|Abril|Maio|Junho|Julho|Agosto|Setembro|Outubro|Novembro|Dezembro)"
            r"\s*[/\-]\s*(20\d{2})\b",
            texto,
            re.IGNORECASE,
        )
        if m_livre:
            mes_raw = m_livre.group(1).upper()
            ano_raw = m_livre.group(2)
            mes_num = MESES_NUM.get(mes_raw) or MESES_NUM.get(mes_raw[:3])
            if mes_num:
                return f"{MESES_PT[mes_num]}/{ano_raw}"

        # Formato numérico MM/YYYY após rótulo de referência
        m_num = re.search(
            r"(?:Referente\s+a|M[êe]s\s+(?:de\s+)?Refer[êe]ncia|Compet[êe]ncia|Ref\.?\s*:?)\s*"
            r"(0?[1-9]|1[0-2])\s*/\s*(20\d{2})\b",
            texto,
            re.IGNORECASE,
        )
        if m_num:
            return f"{MESES_PT[int(m_num.group(1))]}/{m_num.group(2)}"

        # Padrão Fatura ALUP: nome do mês isolado ("Outubro") próximo a "Mês de consumo", combinando com ano do vencimento/emissão
        m_mes_sozinho = re.search(
            r"\b(Janeiro|Fevereiro|Mar[çc]o|Abril|Maio|Junho|Julho|Agosto|Setembro|Outubro|Novembro|Dezembro)\b"
            r"(?:[^\n]{0,40}\n)?\s*(?:M[êe]s\s+de\s+consumo|Consumo\s+total)",
            texto,
            re.IGNORECASE,
        )
        if not m_mes_sozinho:
            m_mes_sozinho = re.search(
                r"M[êe]s\s+de\s+consumo\s*[:\-]?\s*"
                r"(Janeiro|Fevereiro|Mar[çc]o|Abril|Maio|Junho|Julho|Agosto|Setembro|Outubro|Novembro|Dezembro)\b",
                texto,
                re.IGNORECASE,
            )
        if m_mes_sozinho:
            mes_raw = m_mes_sozinho.group(1).upper()
            mes_num = MESES_NUM.get(mes_raw) or MESES_NUM.get(mes_raw[:3])
            m_data_ref = re.search(r"(\d{2})/(\d{2})/(20\d{2}|\d{2})", texto)
            if mes_num and m_data_ref:
                mes_doc = int(m_data_ref.group(2))
                ano_doc = int(m_data_ref.group(3) if len(m_data_ref.group(3)) == 4 else "20" + m_data_ref.group(3))
                if mes_num >= 10 and mes_doc <= 2:
                    ano_doc -= 1
                return f"{MESES_PT[mes_num]}/{ano_doc}"

    # 2. Busca no nome do arquivo (ex: "Fatura_OUT_2026.pdf" ou "2026-10_Caixa3.pdf")
    if nome_arquivo:
        m_fn = re.search(
            r"(?:^|[^A-Z0-9])(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ|"
            r"Janeiro|Fevereiro|Mar[çc]o|Abril|Maio|Junho|Julho|Agosto|Setembro|Outubro|Novembro|Dezembro)"
            r"[\s._-]*(20\d{2})(?:[^0-9]|$)",
            nome_arquivo,
            re.IGNORECASE,
        )
        if m_fn:
            mes_raw = m_fn.group(1).upper()
            ano_raw = m_fn.group(2)
            mes_num = MESES_NUM.get(mes_raw) or MESES_NUM.get(mes_raw[:3])
            if mes_num:
                return f"{MESES_PT[mes_num]}/{ano_raw}"

        m_iso = re.search(r"(?:^|[^0-9])(20\d{2})[._-](0[1-9]|1[0-2])(?:[^0-9]|$)", nome_arquivo)
        if m_iso:
            return f"{MESES_PT[int(m_iso.group(2))]}/{m_iso.group(1)}"

    # 3. Para DANFE / Fatura Alupar-ACE: consumo é o mês anterior à DATA DA EMISSÃO (ex: Emissão 11/11/2026 -> OUT/2026)
    if texto and modo_alupar:
        m_emis = re.search(
            r"(?:DATA\s+DA\s+EMISS[ÃA]O|EMISS[ÃA]O)\s*[:\-]?\s*(\d{2})/(\d{2})/(20\d{2})",
            texto,
            re.IGNORECASE,
        )
        if m_emis:
            return mes_anterior(int(m_emis.group(2)), int(m_emis.group(3)))

        m_venc_alup = re.search(r"(\d{2})/(\d{2})/(20\d{2}|\d{2})", texto)
        if m_venc_alup:
            mes_v = int(m_venc_alup.group(2))
            ano_v = int(m_venc_alup.group(3) if len(m_venc_alup.group(3)) == 4 else "20" + m_venc_alup.group(3))
            mes_c = mes_v - 2
            ano_c = ano_v
            if mes_c <= 0:
                mes_c += 12
                ano_c -= 1
            return f"{MESES_PT[mes_c]}/{ano_c}"

    # 4. Para CEMIG/distribuidora: mês anterior ao vencimento
    if texto:
        m_venc = re.search(r"Vencimento\s*[:\-]?\s*(\d{2})/(\d{2})/(20\d{2}|\d{2})", texto, re.IGNORECASE)
        if m_venc:
            mes_v = int(m_venc.group(2))
            ano_v = int(m_venc.group(3) if len(m_venc.group(3)) == 4 else "20" + m_venc.group(3))
            return mes_anterior(mes_v, ano_v)

    return None


def ref_para_ordem_cronologica(ref_str: Optional[str]) -> str:
    """Converte OUT/2026 -> 2026-10 para ordenação cronológica; None -> 9999-99."""
    if not ref_str or "/" not in ref_str:
        return "9999-99"
    mes_txt, ano_txt = ref_str.split("/", 1)
    mes_num = MESES_NUM.get(mes_txt.strip().upper(), 99)
    return f"{ano_txt.strip()}-{mes_num:02d}"


def extrair_texto_pdf(pdf_bytes: bytes) -> str:
    """Extrai texto de todas as páginas com 4 camadas: pypdf -> pdfplumber -> pdfminer -> OCR (pypdfium2 + rapidocr)."""
    partes: List[str] = []
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        for page in reader.pages:
            t = page.extract_text() or ""
            if t.strip():
                partes.append(t)
    except Exception:
        pass
    texto = "\n".join(partes)

    if len(texto.strip()) < 40:
        try:
            import pdfplumber
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                partes_pl = [(p.extract_text() or "") for p in pdf.pages]
            t2 = "\n".join(partes_pl)
            if len(t2.strip()) > len(texto.strip()):
                texto = t2
        except Exception:
            pass

    if len(texto.strip()) < 40:
        try:
            from pdfminer.high_level import extract_text as pdfminer_extract
            t3 = pdfminer_extract(io.BytesIO(pdf_bytes)) or ""
            if len(t3.strip()) > len(texto.strip()):
                texto = t3
        except Exception:
            pass

    if len(texto.strip()) < 40:
        try:
            import numpy as np
            import pypdfium2 as pdfium
            from rapidocr_onnxruntime import RapidOCR

            ocr_engine = RapidOCR()
            pdf_doc = pdfium.PdfDocument(pdf_bytes)
            ocr_partes: List[str] = []
            for page_idx in range(len(pdf_doc)):
                page = pdf_doc[page_idx]
                bitmap = page.render(scale=2.2)
                pil_img = bitmap.to_pil()
                result, _ = ocr_engine(np.array(pil_img))
                if result:
                    ocr_partes.append("\n".join(item[1] for item in result if len(item) >= 2))
            t_ocr = "\n".join(ocr_partes)
            if len(t_ocr.strip()) > len(texto.strip()):
                texto = t_ocr
        except Exception:
            pass

    return texto


def detectar_concessionaria(texto: str, nome_arquivo: str = "") -> str:
    """Detecta ALUPAR/ACE antes de CEMIG (pois relatórios ACE citam 'Distribuidora: CEMIG-D')."""
    t = f"{texto}\n{nome_arquivo}".upper()
    if (
        "ALUPAR" in t
        or "ALUP.IO" in t
        or re.search(r"\bALUP\b", t)
        or "ACE COMERCIALIZADORA" in t
        or "COMERCIALIZADORA DE ENERGIA" in t
        or re.search(r"(?:^|[^A-Z0-9])ACE(?:[^A-Z0-9]|$)", t)
    ):
        return "ALUPAR / ACE"
    if "NETZ" in t:
        return "NETZ"
    if "VAGALUME" in t or "COMERC" in t:
        return "SOU VAGALUME / COMERC"
    if "CEMIG" in t:
        return "CEMIG"
    return "CEMIG"


def inferir_nome_unidade(
    uc_numerica: str,
    nome_arquivo: str,
    texto: str,
    mapa_ucs_extra: Optional[Dict[str, str]] = None,
) -> str:
    """Resolve nome da unidade pela UC (base extra + base antiga 30... + base atual), fallback nome do arquivo."""
    if uc_numerica:
        if mapa_ucs_extra and uc_numerica in mapa_ucs_extra:
            return mapa_ucs_extra[uc_numerica]
        if uc_numerica in UC_PARA_UNIDADE:
            return UC_PARA_UNIDADE[uc_numerica]

    base = os.path.splitext(os.path.basename(nome_arquivo))[0]
    base_sem_uc = re.sub(r"[_\-\s]*\d{6,14}$", "", base).strip(" _-")
    if base_sem_uc and base_sem_uc.upper() not in {
        "FATURA", "CONTA", "CEMIG", "ENERGIA", "PDF", "DANFE", "RELATORIO", "RELATÓRIO", "ALUPAR", "ACE"
    }:
        return base_sem_uc

    m_tit = re.search(
        r"(?:EEE\s+[A-ZÀ-Ú\s]+|ETA\s+[A-ZÀ-Ú\s]+|EEAT\s+[A-ZÀ-Ú\s]+|EPAR\b|SISTEMA\s+PRODUTOR[^\n|]+)",
        texto or "",
        re.IGNORECASE,
    )
    if m_tit:
        return m_tit.group(0).strip().title()

    return f"UC {uc_numerica}" if uc_numerica else (base or "Unidade Não Identificada")


def detectar_injecao(texto: str, nome_arquivo: str = "") -> bool:
    """Detecta indícios de GD / Energia Injetada / SCEE / compensação em faturas CEMIG."""
    combined = f"{texto}\n{nome_arquivo}"
    padroes = [
        r"SALDO\s+ATUAL\s+DE\s+GERA[ÇC][ÃA]O",
        r"Energia\s+SCEE",
        r"Energia\s+compensada",
        r"Energia\s+Injetada",
        r"sistema\s+de\s+compensa[çc][ãa]o\s+de\s+energia",
        r"(?:^|[^A-Z0-9])GD(?:[\s_-]*(?:I|II|1|2))?(?:[^A-Z0-9]|$)",
        r"(?:^|[^A-Z0-9])INJETAD[OA](?:[^A-Z0-9]|$)",
        r"(?:^|[^A-Z0-9])GERA[ÇC][ÃA]O[\s_-]+DISTRIBU[ÍI]DA(?:[^A-Z0-9]|$)",
    ]
    return any(re.search(p, combined, re.IGNORECASE) for p in padroes)


def _montar_linhas_saida(
    *,
    arquivo: str,
    concessionaria: str,
    tipo_linha_principal: str = "FATURA / CATIVO",
    uc: str,
    uc_formatada: str,
    unidade: str,
    referencia: Optional[str],
    vencimento: Optional[str],
    endereco: Optional[str],
    kwh_medido: Optional[float],
    kwh_cativo: Optional[float],
    valor_cativo: Optional[float],
    kwh_injetado: Optional[float],
    valor_injetado: Optional[float],
    outros_valores: Optional[float],
    valor_total: Optional[float],
    saldo_geracao: Optional[float],
    tem_injecao: bool,
    pendencias: List[str],
    notas_informativas: Optional[List[str]] = None,
) -> List[Dict[str, Any]]:
    lista_pend = list(pendencias)
    if not referencia:
        lista_pend.insert(0, "Mês de referência não lido (preencher manualmente)")

    ordem_mes = ref_para_ordem_cronologica(referencia)
    status = "PENDENTE REVISÃO MANUAL" if lista_pend else "OK"
    todas_notas = lista_pend + list(notas_informativas or [])
    obs_texto = "; ".join(todas_notas)

    linha_principal: Dict[str, Any] = {
        "tipo_linha": tipo_linha_principal,
        "status": status,
        "arquivo": arquivo,
        "concessionaria": concessionaria,
        "uc": uc or None,
        "uc_formatada": (uc_formatada or uc) or None,
        "unidade": unidade,
        "referencia": referencia,
        "ordem_mes": ordem_mes,
        "vencimento": vencimento or None,
        "endereco": endereco or None,
        "kwh_medido": kwh_medido,
        "kwh_cativo": kwh_cativo,
        "valor_cativo": valor_cativo,
        "kwh_injetado": None if tem_injecao else kwh_injetado,
        "valor_injetado": None if tem_injecao else valor_injetado,
        "outros_valores": outros_valores,
        "valor_total": valor_total,
        "saldo_geracao": saldo_geracao,
        "tem_injecao": tem_injecao,
        "observacao": obs_texto,
    }

    linhas = [linha_principal]

    if tem_injecao:
        pendencias_inj = list(lista_pend)
        if kwh_injetado is None:
            pendencias_inj.append("kWh injetado/compensado não lido (preencher manualmente)")
        if valor_injetado is None:
            pendencias_inj.append("Valor energia injetada não lido (preencher manualmente)")

        linha_injetada: Dict[str, Any] = {
            "tipo_linha": "ENERGIA INJETADA",
            "status": "PENDENTE REVISÃO MANUAL" if pendencias_inj else "OK",
            "arquivo": arquivo,
            "concessionaria": concessionaria,
            "uc": uc or None,
            "uc_formatada": (uc_formatada or uc) or None,
            "unidade": f"{unidade} - Energia Injetada",
            "referencia": referencia,
            "ordem_mes": ordem_mes,
            "vencimento": vencimento or None,
            "endereco": endereco or None,
            "kwh_medido": None,
            "kwh_cativo": None,
            "valor_cativo": None,
            "kwh_injetado": kwh_injetado,
            "valor_injetado": valor_injetado,
            "outros_valores": None,
            "valor_total": valor_injetado,
            "saldo_geracao": saldo_geracao,
            "tem_injecao": True,
            "observacao": "; ".join(pendencias_inj),
        }
        linhas.append(linha_injetada)

    return linhas


def parse_fatura_alupar_ace(
    texto: str,
    nome_arquivo: str = "",
    mapa_ucs_extra: Optional[Dict[str, str]] = None,
) -> List[Dict[str, Any]]:
    """
    Parser dedicado para documentos ALUPAR / ACE Comercializadora (Fatura ALUP, DANFE NF-e e Relatório de Faturamento).
    - Reconhece UCs da base antiga (30...) e atual.
    - Insere SOMENTE VALOR (kWh permanece em branco/None conforme regra operacional).
    """
    pendencias: List[str] = []
    notas: List[str] = []

    is_danfe = bool(re.search(r"\bDANFE\b|CHAVE\s+DE\s+ACESSO|NOTA\s+FISCAL\s+ELETR[ÔO]NICA", texto, re.IGNORECASE))
    is_relatorio = bool(re.search(r"Relat[óo]rio\s+de\s+Faturamento|Detalhamento\s+da\s+Fatura", texto, re.IGNORECASE))
    subtipo = "ALUPAR / ACE (DANFE)" if is_danfe else ("ALUPAR / ACE (Relatório)" if is_relatorio else "ALUPAR / ACE")

    uc_match = re.search(
        r"(?:C[óo]digo\s+da\s+UC|N[º°o]?\s*UC|Unidade\s+Consumidora|C[óo]digo)\s*[:\-#]?\s*(\d{8,13})",
        texto,
        re.IGNORECASE,
    )
    if not uc_match:
        uc_match = re.search(r"\b(30\d{8})\b", texto)
    if not uc_match:
        uc_match = re.search(r"(\d{8,13})", nome_arquivo)

    uc_numerica = re.sub(r"\D", "", uc_match.group(1)) if uc_match else ""
    if not uc_numerica:
        pendencias.append("UC não localizada (preencher manualmente)")

    referencia = extrair_referencia_individual(texto, nome_arquivo, modo_alupar=True)

    vencimento: Optional[str] = None
    m_v1 = re.search(r"Vencimento\s*[:\-]?\s*(\d{2}/\d{2}/\d{2,4})", texto, re.IGNORECASE)
    if m_v1:
        vencimento = normalizar_data_ddmmyyyy(m_v1.group(1))
    if not vencimento:
        m_v2 = re.search(r"(\d{2}/\d{2}/\d{2,4})\s+(?:R\$\s*[\d.,]+\s*)?\n\s*Vencimento", texto, re.IGNORECASE)
        if m_v2:
            vencimento = normalizar_data_ddmmyyyy(m_v2.group(1))
    if not vencimento and is_danfe:
        m_v3 = re.search(r"Duplicata\s*:?\s*\d+\s*R\$\s*[\d.,]+\s*(\d{2}/\d{2}/\d{2,4})", texto, re.IGNORECASE)
        if m_v3:
            vencimento = normalizar_data_ddmmyyyy(m_v3.group(1))
    if not vencimento:
        if is_relatorio:
            notas.append("Relatório sem vencimento impresso")
        else:
            notas.append("Vencimento não localizado")

    endereco: Optional[str] = None
    m_end_fatura = re.search(
        r"Endere[çc]o\s+da\s+UC\s*:\s*(.+?)(?=\n\s*(?:C[óo]digo|CNPJ|Tipo|Vencimento)|$)",
        texto,
        re.IGNORECASE | re.DOTALL,
    )
    if m_end_fatura:
        endereco = re.sub(r"\s*\n\s*", " ", m_end_fatura.group(1)).strip()

    if not endereco and is_danfe:
        m_end_danfe = re.search(
            r"N[º°o]?\s*UC\s*\d{8,13}\s+([^|\n]+)",
            texto,
            re.IGNORECASE,
        )
        if m_end_danfe:
            endereco = re.sub(r"\s+", " ", m_end_danfe.group(1)).strip()
        else:
            m_end_dest = re.search(
                r"DESTINAT[ÁA]RIO.*?ENDERE[ÇC]O\s*\n\s*([^\n]+)",
                texto,
                re.IGNORECASE | re.DOTALL,
            )
            if m_end_dest:
                endereco = m_end_dest.group(1).strip()

    if not endereco:
        if is_relatorio:
            notas.append("Relatório sem endereço impresso")
        else:
            notas.append("Endereço não localizado")

    valor_total: Optional[float] = None
    padroes_valor = [
        r"Total\s+a\s+Pagar\s*[:\-]?\s*R\$\s*([\d.,]+)",
        r"R\$\s*([\d.,]+)\s*-\s*com\s+ICMS",
        r"VALOR\s+TOTAL\s+DA\s+NOTA\s*(?:R\$)?\s*([\d.,]+)",
        r"Valor\s+L[íi]quido\s*[:\-]?\s*R\$\s*([\d.,]+)",
        r"Faturamento\s+Alup\s*R\$\s*[\d.,]+\s*R\$\s*([\d.,]+)",
        r"R\$\s*([\d.,]+)\s*\n\s*Valor\s+a\s+pagar",
    ]
    for pat in padroes_valor:
        mv = re.search(pat, texto, re.IGNORECASE)
        if mv:
            val_cand = parse_brl_number(mv.group(1))
            if val_cand is not None and val_cand > 0:
                valor_total = val_cand
                break

    if valor_total is None:
        pendencias.append("Valor total não lido (preencher manualmente)")

    notas.append("Alupar/ACE: preenchimento somente em R$ (sem kWh)")
    unidade = inferir_nome_unidade(uc_numerica, nome_arquivo, texto, mapa_ucs_extra)

    return _montar_linhas_saida(
        arquivo=nome_arquivo,
        concessionaria="ALUPAR / ACE",
        tipo_linha_principal=subtipo,
        uc=uc_numerica,
        uc_formatada=uc_numerica,
        unidade=unidade,
        referencia=referencia,
        vencimento=vencimento,
        endereco=endereco,
        kwh_medido=None,
        kwh_cativo=None,
        valor_cativo=None,
        kwh_injetado=None,
        valor_injetado=valor_total,
        outros_valores=None,
        valor_total=valor_total,
        saldo_geracao=None,
        tem_injecao=False,
        pendencias=pendencias,
        notas_informativas=notas,
    )


def parse_fatura_cemig(
    texto: str,
    nome_arquivo: str = "",
    mapa_ucs_extra: Optional[Dict[str, str]] = None,
) -> List[Dict[str, Any]]:
    """
    Parser resiliente CEMIG (Grupo B e Grupo A): nunca aborta por falha parcial.
    Retorna lista com 1 linha (fatura) ou 2 linhas (fatura + energia injetada),
    deixando em branco (None) qualquer campo que não pôde ser lido.
    """
    pendencias: List[str] = []

    uc_match = re.search(
        r"(?:N\.?[º°o]\s*DA\s*UNIDADE\s*CONSUMIDORA|UNIDADE\s+CONSUMIDORA)\s*[:\-]?\s*"
        r"(\d{1,2}\.\d{3}\.\d{3}\.\d{3}-\d{2}|\d{10,13})",
        texto,
        re.IGNORECASE,
    )
    if not uc_match:
        uc_match = re.search(r"\b(\d{1,2}\.\d{3}\.\d{3}\.\d{3}-\d{2})\b", texto)

    uc_formatada = uc_match.group(1) if uc_match else ""
    uc_numerica = re.sub(r"\D", "", uc_formatada)

    if not uc_numerica:
        m_fn = re.search(r"(\d{10,13})", nome_arquivo)
        if m_fn:
            uc_numerica = m_fn.group(1)
            uc_formatada = uc_numerica
            pendencias.append("UC obtida pelo nome do arquivo (não localizada no texto do PDF)")
        else:
            pendencias.append("UC não localizada (preencher manualmente)")

    referencia = extrair_referencia_individual(texto, nome_arquivo, modo_alupar=False)
    venc_match = re.search(r"Vencimento\s*[:\-]?\s*(\d{2}/\d{2}/\d{2,4})", texto, re.IGNORECASE)
    vencimento = normalizar_data_ddmmyyyy(venc_match.group(1)) if venc_match else None
    if not vencimento:
        pendencias.append("Vencimento não lido")

    end_match = re.search(
        r"((?:RUA|AV|AVENIDA|RODOVIA|ALM|ALAMEDA|PRACA|PRAÇA|TRAVESSA|ESTRADA|VIA|FAZENDA|SITIO|CHACARA)\b"
        r"[^\n]+(?:\n[^\n]+){0,2}?\n\s*\d{5}-\d{3}\s+[A-ZÀ-Ú\s]+,\s*MG)",
        texto,
        re.IGNORECASE,
    )
    endereco = re.sub(r"\s*\n\s*", " - ", end_match.group(1).strip()) if end_match else None
    if not endereco:
        pendencias.append("Endereço não lido")

    tot_match = re.search(
        r"(?:Valor\s+a\s+pagar\s*\(R\$\)|Total\s+a\s+pagar\s*R\$)\s*([\d.,]+)",
        texto,
        re.IGNORECASE,
    )
    if not tot_match:
        tot_match = re.search(r"\bTOTAL\b[^\d\n]*([\d.,]+)", texto, re.IGNORECASE)
    valor_total = parse_brl_number(tot_match.group(1)) if tot_match else None
    if valor_total is None:
        pendencias.append("Valor total a pagar não lido (preencher manualmente)")

    tem_injecao = detectar_injecao(texto, nome_arquivo)

    kwh_cativo_acc = 0.0
    valor_cativo_acc = 0.0
    achou_cativo = False

    for m in re.finditer(
        r"Energia\s+(?:El[ée]trica|Ativa)(?:\s+(?:Ponta|Fora\s+Ponta|FP|[ÚU]nico))?\s*(?:\|\s*)?kWh\s*(?:\|\s*)?([\d.,]+)\s*(?:\|\s*)?([\d.,]+)\s*(?:\|\s*)?(-?[\d.,]+)",
        texto,
        re.IGNORECASE,
    ):
        q = parse_brl_number(m.group(1))
        v = parse_brl_number(m.group(3))
        if q is not None:
            kwh_cativo_acc += q
            achou_cativo = True
        if v is not None:
            valor_cativo_acc += v
            achou_cativo = True

    for m in re.finditer(
        r"Custo\s+de\s+Disponibilidade\s*(?:\|\s*)*([\d.,]+)\s*(?:\|\s*)?(-?[\d.,]+)",
        texto,
        re.IGNORECASE,
    ):
        v = parse_brl_number(m.group(2))
        if v is not None:
            valor_cativo_acc += v
            achou_cativo = True

    kwh_cativo: Optional[float] = round(kwh_cativo_acc, 2) if achou_cativo else None
    valor_cativo: Optional[float] = round(valor_cativo_acc, 2) if achou_cativo else None
    if not achou_cativo:
        pendencias.append("Itens cativos/disponibilidade não lidos (preencher manualmente)")

    kwh_inj_acc = 0.0
    val_inj_acc = 0.0
    achou_kwh_inj = False
    achou_val_inj = False

    for m in re.finditer(
        r"Energia\s+(?:SCEE|Injetada)[^\n|]*\s*(?:\|\s*)?kWh\s*(?:\|\s*)?([\d.,]+)\s*(?:\|\s*)?([\d.,]+)\s*(?:\|\s*)?(-?[\d.,]+)",
        texto,
        re.IGNORECASE,
    ):
        q = parse_brl_number(m.group(1))
        v = parse_brl_number(m.group(3))
        if q is not None:
            kwh_inj_acc += q
            achou_kwh_inj = True
        if v is not None:
            val_inj_acc += v
            achou_val_inj = True

    for m in re.finditer(
        r"Energia\s+compensada\s+GD[^\n|]*\s*(?:\|\s*)?kWh\s*(?:\|\s*)?([\d.,]+)\s*(?:\|\s*)?([\d.,]+)\s*(?:\|\s*)?(-?[\d.,]+)",
        texto,
        re.IGNORECASE,
    ):
        v = parse_brl_number(m.group(3))
        if v is not None:
            val_inj_acc += v
            achou_val_inj = True

    kwh_injetado: Optional[float] = round(kwh_inj_acc, 2) if achou_kwh_inj else None
    valor_injetado: Optional[float] = round(val_inj_acc, 2) if achou_val_inj else None

    outros_acc = 0.0
    achou_outros = False
    for m in re.finditer(
        r"(?:Contrib\s+Ilum\s+Publica[^\n|]*|Compensa[çc][ãa]o\s+DIC[^\n|]*)\s*(?:\|\s*)*(-?[\d.,]+)",
        texto,
        re.IGNORECASE,
    ):
        v = parse_brl_number(m.group(1))
        if v is not None:
            outros_acc += v
            achou_outros = True
    outros_valores: Optional[float] = round(outros_acc, 2) if achou_outros else 0.0

    kwh_med_acc = 0.0
    achou_medidor = False
    for m in re.finditer(
        r"Energia\s+kWh\s*\|\s*[^\s|]+\s*\|\s*[\d.,]+\s*\|\s*[\d.,]+\s*\|\s*[\d.,]+\s*\|\s*([\d.,]+)",
        texto,
        re.IGNORECASE,
    ):
        q = parse_brl_number(m.group(1))
        if q is not None:
            kwh_med_acc += q
            achou_medidor = True

    if not achou_medidor:
        for m in re.finditer(
            r"Energia\s+kWh\s+[^\s]+\s+[\d.,]+\s+[\d.,]+\s+[\d.,]+\s+([\d.,]+)",
            texto,
            re.IGNORECASE,
        ):
            q = parse_brl_number(m.group(1))
            if q is not None:
                kwh_med_acc += q
                achou_medidor = True

    kwh_medido: Optional[float] = round(kwh_med_acc, 2) if achou_medidor else None

    saldo_match = re.search(
        r"SALDO\s+ATUAL\s+DE\s+GERA[ÇC][ÃA]O\s*:\s*([\d.,]+)\s*kWh",
        texto,
        re.IGNORECASE,
    )
    saldo_geracao: Optional[float] = parse_brl_number(saldo_match.group(1)) if saldo_match else None

    unidade = inferir_nome_unidade(uc_numerica, nome_arquivo, texto, mapa_ucs_extra)

    m_fn_uc = re.search(r"(\d{11,13})", nome_arquivo)
    if m_fn_uc and uc_numerica and m_fn_uc.group(1) != uc_numerica:
        pendencias.append(
            f"UC do arquivo ({m_fn_uc.group(1)}) difere da UC interna do PDF ({uc_numerica})"
        )

    return _montar_linhas_saida(
        arquivo=nome_arquivo,
        concessionaria="CEMIG",
        tipo_linha_principal="FATURA / CATIVO",
        uc=uc_numerica,
        uc_formatada=uc_formatada,
        unidade=unidade,
        referencia=referencia,
        vencimento=vencimento,
        endereco=endereco,
        kwh_medido=kwh_medido,
        kwh_cativo=kwh_cativo,
        valor_cativo=valor_cativo,
        kwh_injetado=kwh_injetado,
        valor_injetado=valor_injetado,
        outros_valores=outros_valores,
        valor_total=valor_total,
        saldo_geracao=saldo_geracao,
        tem_injecao=tem_injecao,
        pendencias=pendencias,
    )


def parse_fatura_generica(
    texto: str,
    concessionaria: str,
    nome_arquivo: str = "",
    mapa_ucs_extra: Optional[Dict[str, str]] = None,
) -> List[Dict[str, Any]]:
    """Parser resiliente para NETZ e SOU VAGALUME/COMERC."""
    pendencias: List[str] = []

    uc_match = re.search(
        r"(?:UC|Unidade\s+Consumidora|Instala[çc][ãa]o)\s*[:\-#]?\s*([\d.\-/]{6,20})",
        texto,
        re.IGNORECASE,
    )
    uc_formatada = uc_match.group(1).strip() if uc_match else ""
    uc_numerica = re.sub(r"\D", "", uc_formatada)
    if not uc_numerica:
        m_fn = re.search(r"(\d{6,13})", nome_arquivo)
        if m_fn:
            uc_numerica = m_fn.group(1)
            uc_formatada = uc_numerica
            pendencias.append("UC obtida pelo nome do arquivo")
        else:
            pendencias.append("UC não localizada (preencher manualmente)")

    referencia = extrair_referencia_individual(texto, nome_arquivo, modo_alupar=False)
    venc_match = re.search(r"Vencimento\s*[:\-]?\s*(\d{2}/\d{2}/\d{2,4})", texto, re.IGNORECASE)
    vencimento = normalizar_data_ddmmyyyy(venc_match.group(1)) if venc_match else None
    if not vencimento:
        pendencias.append("Vencimento não lido")

    end_match = re.search(
        r"((?:RUA|AV|AVENIDA|RODOVIA|ALM|ALAMEDA|ESTRADA)\b[^\n]+(?:\n[^\n]+){0,2})",
        texto,
        re.IGNORECASE,
    )
    endereco = re.sub(r"\s*\n\s*", " - ", end_match.group(1).strip()) if end_match else None
    if not endereco:
        pendencias.append("Endereço não lido")

    tot_match = re.search(
        r"(?:Valor\s+Total|Total\s+a\s+Pagar|Valor\s+do\s+Documento|Valor\s+L[íi]quido)\s*[:\-]?\s*(?:R\$)?\s*([\d.,]+)",
        texto,
        re.IGNORECASE,
    )
    valor_total = parse_brl_number(tot_match.group(1)) if tot_match else None
    if valor_total is None:
        pendencias.append("Valor total não lido (preencher manualmente)")

    kwh_match = re.search(
        r"(?:Energia\s+(?:Ativa|Compensada|Injetada|Contratada|Consumida)|Quantidade)\s*[:\-]?\s*([\d.,]+)\s*(?:kWh|MWh)?",
        texto,
        re.IGNORECASE,
    )
    kwh_val = parse_brl_number(kwh_match.group(1)) if kwh_match else None
    if kwh_val is not None and kwh_match and "MWH" in kwh_match.group(0).upper():
        kwh_val *= 1000.0
    if kwh_val is None:
        pendencias.append("Quantidade kWh não lida (preencher manualmente)")

    unidade = inferir_nome_unidade(uc_numerica, nome_arquivo, texto, mapa_ucs_extra)

    return _montar_linhas_saida(
        arquivo=nome_arquivo,
        concessionaria=concessionaria,
        tipo_linha_principal="ENERGIA INJETADA",
        uc=uc_numerica,
        uc_formatada=uc_formatada,
        unidade=unidade,
        referencia=referencia,
        vencimento=vencimento,
        endereco=endereco,
        kwh_medido=kwh_val,
        kwh_cativo=None,
        valor_cativo=None,
        kwh_injetado=kwh_val,
        valor_injetado=valor_total,
        outros_valores=None,
        valor_total=valor_total,
        saldo_geracao=None,
        tem_injecao=False,
        pendencias=pendencias,
    )


def processar_arquivo_pdf(
    pdf_bytes: bytes,
    nome_arquivo: str,
    mapa_ucs_extra: Optional[Dict[str, str]] = None,
) -> List[Dict[str, Any]]:
    """
    Processa um PDF e NUNCA lança exceção bloqueante.
    Se o PDF estiver corrompido ou ilegível mesmo após OCR, cria a(s) linha(s)
    com campos vazios (None) para preenchimento manual.
    """
    texto = ""
    erro_leitura = ""
    try:
        texto = extrair_texto_pdf(pdf_bytes)
    except Exception as exc:
        erro_leitura = f"Falha ao abrir PDF ({exc})"

    conc = detectar_concessionaria(texto, nome_arquivo)

    try:
        if not texto.strip():
            raise ValueError(erro_leitura or "PDF sem texto legível mesmo após OCR")
        if conc == "ALUPAR / ACE":
            return parse_fatura_alupar_ace(texto, nome_arquivo, mapa_ucs_extra)
        if conc == "CEMIG":
            return parse_fatura_cemig(texto, nome_arquivo, mapa_ucs_extra)
        return parse_fatura_generica(texto, conc, nome_arquivo, mapa_ucs_extra)
    except Exception as exc:
        m_fn = re.search(r"(\d{6,13})", nome_arquivo)
        uc_num = m_fn.group(1) if m_fn else ""
        unidade = inferir_nome_unidade(uc_num, nome_arquivo, texto, mapa_ucs_extra)
        is_alup = conc == "ALUPAR / ACE"
        referencia = extrair_referencia_individual(texto, nome_arquivo, modo_alupar=is_alup)
        tem_inj = False if is_alup else detectar_injecao(texto, nome_arquivo)
        motivo = f"Erro na leitura automática: {exc} — linha criada para inserção manual"

        return _montar_linhas_saida(
            arquivo=nome_arquivo,
            concessionaria=conc,
            tipo_linha_principal="ALUPAR / ACE" if is_alup else "FATURA / CATIVO",
            uc=uc_num,
            uc_formatada=uc_num,
            unidade=unidade,
            referencia=referencia,
            vencimento=None,
            endereco=None,
            kwh_medido=None,
            kwh_cativo=None,
            valor_cativo=None,
            kwh_injetado=None,
            valor_injetado=None,
            outros_valores=None,
            valor_total=None,
            saldo_geracao=None,
            tem_injecao=tem_inj,
            pendencias=[motivo],
        )


def processar_uploads(
    arquivos: List[Any],
    on_progress: Optional[Callable[[int, int, str], None]] = None,
    mapa_ucs_extra: Optional[Dict[str, str]] = None,
    **_: Any,
) -> List[Dict[str, Any]]:
    """Recebe lista de UploadedFile (PDF ou ZIP) de vários meses e retorna linhas ordenadas por mês e unidade."""
    itens_pdf: List[tuple[str, bytes]] = []
    erros_zip: List[str] = []

    for arq in arquivos:
        nome = getattr(arq, "name", "fatura.pdf")
        raw = arq.getvalue() if hasattr(arq, "getvalue") else (arq.read() if hasattr(arq, "read") else arq)
        if nome.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for info in zf.infolist():
                        if info.is_dir() or not info.filename.lower().endswith(".pdf"):
                            continue
                        itens_pdf.append((os.path.basename(info.filename), zf.read(info.filename)))
            except Exception as exc:
                erros_zip.append(f"{nome} (ZIP inválido: {exc})")
        elif nome.lower().endswith(".pdf"):
            itens_pdf.append((nome, raw))

    resultados: List[Dict[str, Any]] = []
    total = len(itens_pdf) + len(erros_zip)

    for idx, (nome_pdf, pdf_bytes) in enumerate(itens_pdf, start=1):
        if on_progress:
            on_progress(idx, max(total, 1), nome_pdf)
        resultados.extend(processar_arquivo_pdf(pdf_bytes, nome_pdf, mapa_ucs_extra))

    for offset, nome_erro in enumerate(erros_zip, start=len(itens_pdf) + 1):
        if on_progress:
            on_progress(offset, max(total, 1), nome_erro)
        resultados.extend(processar_arquivo_pdf(b"", nome_erro, mapa_ucs_extra))

    resultados.sort(
        key=lambda r: (
            r.get("ordem_mes", "9999-99"),
            (r.get("unidade") or "").upper(),
            r.get("uc") or "",
            0 if r.get("tipo_linha") == "FATURA / CATIVO" else 1,
        )
    )
    return resultados
