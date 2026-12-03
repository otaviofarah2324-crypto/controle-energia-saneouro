"""Geração e atualização da planilha Excel de controle de energia SANEOURO.

Agrupa cronologicamente por mês e ordena alfabeticamente por unidade, mantendo linhas
com leitura parcial/falha no mês correspondente com células não lidas em branco (None)
e destacadas em amarelo suave para preenchimento manual.
"""

import io
from collections import defaultdict
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


COLUNAS_PADRAO = [
    "Mês Ref.",
    "Tipo",
    "Status Leitura",
    "Unidade",
    "UC",
    "Concessionária",
    "Vencimento",
    "Consumo Medido (kWh)",
    "Consumo Cativo (kWh)",
    "Valor Cativo / Disp. (R$)",
    "Energia Injetada / GD (kWh)",
    "Valor GD / Mercado Livre (R$)",
    "CIP / Outros (R$)",
    "Valor Total Fatura (R$)",
    "Saldo Geração (kWh)",
    "Endereço",
    "Arquivo",
    "Observação",
]


def gerar_planilha_excel(
    registros: List[Dict[str, Any]],
    planilha_base_bytes: Optional[bytes] = None,
) -> bytes:
    """Cria ou atualiza planilha Excel agrupada cronologicamente por mês e ordenada alfabeticamente por unidade."""
    if planilha_base_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(planilha_base_bytes))
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Controle Energia"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    pendente_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    injetada_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    alupar_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    if ws.max_row == 1 and ws.cell(1, 1).value is None:
        for col_idx, titulo in enumerate(COLUNAS_PADRAO, start=1):
            cell = ws.cell(1, col_idx, titulo)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[1].height = 24
        ws.freeze_panes = "A2"

    ordenados = sorted(
        registros,
        key=lambda r: (
            r.get("ordem_mes", "9999-99"),
            (r.get("unidade") or "").upper(),
            r.get("uc") or "",
            0 if r.get("tipo_linha") == "FATURA / CATIVO" else 1,
        ),
    )

    start_row = ws.max_row + 1
    for idx, reg in enumerate(ordenados):
        row_num = start_row + idx
        is_pendente = reg.get("status") != "OK"
        is_injetada = reg.get("tipo_linha") == "ENERGIA INJETADA"
        is_alupar = reg.get("concessionaria") == "ALUPAR / ACE"

        valores = [
            reg.get("referencia"),
            reg.get("tipo_linha"),
            reg.get("status"),
            reg.get("unidade"),
            reg.get("uc_formatada") or reg.get("uc"),
            reg.get("concessionaria"),
            reg.get("vencimento"),
            reg.get("kwh_medido"),
            reg.get("kwh_cativo"),
            reg.get("valor_cativo"),
            reg.get("kwh_injetado"),
            reg.get("valor_injetado"),
            reg.get("outros_valores"),
            reg.get("valor_total"),
            reg.get("saldo_geracao"),
            reg.get("endereco"),
            reg.get("arquivo"),
            reg.get("observacao"),
        ]
        for col_idx, val in enumerate(valores, start=1):
            cell = ws.cell(row_num, col_idx, val)
            cell.border = border
            if is_pendente:
                cell.fill = pendente_fill
            elif is_injetada:
                cell.fill = injetada_fill
            elif is_alupar:
                cell.fill = alupar_fill
            elif idx % 2 == 1:
                cell.fill = zebra_fill

            if col_idx in (8, 9, 11, 15) and val is not None:
                cell.number_format = "#,##0.00"
            elif col_idx in (10, 12, 13, 14) and val is not None:
                cell.number_format = "R$ #,##0.00"

    for col_idx in range(1, len(COLUNAS_PADRAO) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            (len(str(ws.cell(r, col_idx).value or "")) for r in range(1, ws.max_row + 1)),
            default=12,
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)

    nome_aba_resumo = "Resumo por Mês"
    if nome_aba_resumo in wb.sheetnames:
        del wb[nome_aba_resumo]
    ws_res = wb.create_sheet(title=nome_aba_resumo)

    cols_resumo = [
        "Mês Ref.",
        "Qtd. Linhas",
        "Linhas OK",
        "Linhas Pendentes",
        "Consumo Cativo (kWh)",
        "Valor Cativo / Disp. (R$)",
        "Energia Injetada GD (kWh)",
        "Valor GD / Alupar-ACE (R$)",
        "Valor Total Geral (R$)",
    ]
    for col_idx, titulo in enumerate(cols_resumo, start=1):
        cell = ws_res.cell(1, col_idx, titulo)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws_res.row_dimensions[1].height = 24
    ws_res.freeze_panes = "A2"

    grupos: Dict[tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
    for reg in ordenados:
        chave = (reg.get("ordem_mes", "9999-99"), reg.get("referencia") or "SEM MÊS (MANUAL)")
        grupos[chave].append(reg)

    for idx_m, ((_, mes_label), itens_mes) in enumerate(sorted(grupos.items()), start=2):
        qtd_linhas = len(itens_mes)
        qtd_ok = sum(1 for r in itens_mes if r.get("status") == "OK")
        qtd_pend = sum(1 for r in itens_mes if r.get("status") != "OK")
        kwh_cat = sum((r.get("kwh_cativo") or 0.0) for r in itens_mes)
        val_cat = sum((r.get("valor_cativo") or 0.0) for r in itens_mes)
        kwh_inj = sum((r.get("kwh_injetado") or 0.0) for r in itens_mes if r.get("tipo_linha") == "ENERGIA INJETADA")
        val_gd_alup = sum((r.get("valor_injetado") or 0.0) for r in itens_mes)
        val_tot = sum((r.get("valor_total") or 0.0) for r in itens_mes if r.get("tipo_linha") != "ENERGIA INJETADA")

        linha_res = [
            mes_label, qtd_linhas, qtd_ok, qtd_pend,
            round(kwh_cat, 2), round(val_cat, 2), round(kwh_inj, 2), round(val_gd_alup, 2), round(val_tot, 2),
        ]
        for col_idx, val in enumerate(linha_res, start=1):
            c = ws_res.cell(idx_m, col_idx, val)
            c.border = border
            if col_idx in (5, 7):
                c.number_format = "#,##0.00"
            elif col_idx in (6, 8, 9):
                c.number_format = "R$ #,##0.00"

    for col_idx in range(1, len(cols_resumo) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            (len(str(ws_res.cell(r, col_idx).value or "")) for r in range(1, ws_res.max_row + 1)),
            default=14,
        )
        ws_res.column_dimensions[col_letter].width = min(max(max_len + 4, 15), 35)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
