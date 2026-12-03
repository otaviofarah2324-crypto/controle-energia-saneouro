"""Aplicação Streamlit - Controle de Energia SANEOURO (CEMIG + ALUPAR/ACE + Base UCs Antigas)."""

import importlib

import pandas as pd
import streamlit as st

import rg.config
import rg.extract
import rg.planilha

importlib.reload(rg.config)
importlib.reload(rg.extract)
importlib.reload(rg.planilha)

from rg.extract import carregar_mapa_ucs_extra, processar_uploads
from rg.planilha import gerar_planilha_excel

st.set_page_config(page_title="Controle de Energia SANEOURO", layout="wide")
st.title("Controle de Energia SANEOURO — Leitor em Lote")
st.caption(
    "Lançamento simultâneo de contas CEMIG e ALUPAR / ACE de vários meses. "
    "Base de UCs antigas (30...) e atuais já integrada; contas Alupar/ACE inserem somente valor (sem kWh)."
)

if "registros_processados" not in st.session_state:
    st.session_state["registros_processados"] = None
if "excel_gerado" not in st.session_state:
    st.session_state["excel_gerado"] = None

col_up1, col_up2, col_up3 = st.columns([2, 2, 1.5])
with col_up1:
    arquivos_faturas = st.file_uploader(
        "1. Faturas em PDF ou ZIP (vários meses de uma vez)",
        type=["pdf", "zip"],
        accept_multiple_files=True,
    )
with col_up2:
    planilha_existente = st.file_uploader(
        "2. Planilha base existente (opcional, acrescenta linhas)",
        type=["xlsx"],
        accept_multiple_files=False,
    )
with col_up3:
    planilha_ucs_extra = st.file_uploader(
        "3. Base extra de UCs (opcional)",
        type=["xlsx"],
        accept_multiple_files=False,
        help="Todas as 46 UCs de ucs antigas.xlsx já vêm embutidas. Envie apenas se quiser adicionar novas.",
    )

col_btn1, col_btn2, col_btn3 = st.columns([2, 2, 1])
with col_btn1:
    clicou_processar = st.button(
        "Processar Contas",
        type="primary",
        use_container_width=True,
        disabled=not bool(arquivos_faturas),
    )

with col_btn2:
    if st.session_state["excel_gerado"] is not None:
        st.download_button(
            label="Baixar Planilha Excel (.xlsx)",
            data=st.session_state["excel_gerado"],
            file_name="controle_energia_saneouro.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    else:
        st.button(
            "Baixar Planilha Excel (.xlsx)",
            disabled=True,
            use_container_width=True,
        )

with col_btn3:
    if st.button("Limpar", use_container_width=True):
        st.session_state["registros_processados"] = None
        st.session_state["excel_gerado"] = None
        st.rerun()

if clicou_processar and arquivos_faturas:
    barra = st.progress(0, text="Iniciando leitura das faturas...")
    status_box = st.status("Processando faturas enviadas...", expanded=True)

    mapa_extra = carregar_mapa_ucs_extra(planilha_ucs_extra.getvalue()) if planilha_ucs_extra else None

    def atualizar_progresso(atual: int, total: int, nome_item: str) -> None:
        pct = min(int((atual / max(total, 1)) * 100), 100)
        barra.progress(pct, text=f"Lendo ({atual}/{total}): {nome_item}")

    registros = processar_uploads(
        arquivos_faturas,
        on_progress=atualizar_progresso,
        mapa_ucs_extra=mapa_extra,
    )

    if not registros:
        barra.empty()
        status_box.update(label="Nenhum PDF encontrado nos arquivos enviados.", state="error")
        st.session_state["registros_processados"] = None
        st.session_state["excel_gerado"] = None
    else:
        base_bytes = planilha_existente.getvalue() if planilha_existente else None
        excel_bytes = gerar_planilha_excel(registros, base_bytes)

        st.session_state["registros_processados"] = registros
        st.session_state["excel_gerado"] = excel_bytes

        qtd_ok = sum(1 for r in registros if r["status"] == "OK")
        qtd_pend = sum(1 for r in registros if r["status"] != "OK")
        qtd_alup = sum(1 for r in registros if r["concessionaria"] == "ALUPAR / ACE")

        status_box.write(f"Total de linhas geradas: **{len(registros)}**")
        status_box.write(f"Leituras completas (OK): **{qtd_ok}**")
        status_box.write(f"Contas Alupar / ACE (somente valor): **{qtd_alup}**")
        status_box.write(f"Linhas pendentes de revisão manual: **{qtd_pend}**")
        status_box.update(label="Processamento concluído!", state="complete", expanded=False)
        barra.empty()
        st.rerun()

registros = st.session_state.get("registros_processados")
if registros:
    df = pd.DataFrame(registros)
    df["mes_exibicao"] = df["referencia"].fillna("SEM MÊS (MANUAL)")

    qtd_linhas = len(df)
    qtd_alup = int((df["concessionaria"] == "ALUPAR / ACE").sum())
    qtd_ok = int((df["status"] == "OK").sum())
    qtd_pend = int((df["status"] != "OK").sum())
    meses_unicos = df["referencia"].dropna().nunique()

    tot_faturado = df.loc[df["tipo_linha"] != "ENERGIA INJETADA", "valor_total"].fillna(0).sum()

    st.divider()
    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Linhas Geradas", qtd_linhas)
    m2.metric("Alupar / ACE", qtd_alup)
    m3.metric("Status OK", qtd_ok)
    m4.metric("Pendentes Manual", qtd_pend)
    m5.metric("Meses Distintos", meses_unicos)
    m6.metric("Total Faturado", f"R$ {tot_faturado:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))

    tab_status, tab_planilha, tab_pendencias = st.tabs([
        "Status & Resumo por Mês",
        f"Planilha Completa ({len(df)} linhas)",
        f"Pendências para Inserção Manual ({qtd_pend})",
    ])

    with tab_status:
        st.subheader("Consolidado Cronológico por Mês")
        resumo_rows = []
        for (_, mes_lbl), grp in df.groupby(["ordem_mes", "mes_exibicao"], sort=True):
            resumo_rows.append({
                "Mês Ref.": mes_lbl,
                "Linhas": len(grp),
                "Alupar / ACE": int((grp["concessionaria"] == "ALUPAR / ACE").sum()),
                "OK": int((grp["status"] == "OK").sum()),
                "Pendentes": int((grp["status"] != "OK").sum()),
                "Consumo Cativo (kWh)": round(float(grp["kwh_cativo"].fillna(0).sum()), 2),
                "Valor Cativo / Disp. (R$)": round(float(grp["valor_cativo"].fillna(0).sum()), 2),
                "Valor Alupar / ACE / GD (R$)": round(float(grp["valor_injetado"].fillna(0).sum()), 2),
                "Total Faturado (R$)": round(
                    float(grp.loc[grp["tipo_linha"] != "ENERGIA INJETADA", "valor_total"].fillna(0).sum()), 2
                ),
            })
        st.dataframe(pd.DataFrame(resumo_rows), use_container_width=True, hide_index=True)

        st.subheader("Status por Arquivo Processado")
        status_cols = ["mes_exibicao", "concessionaria", "tipo_linha", "status", "unidade", "uc_formatada", "valor_total", "arquivo", "observacao"]
        st.dataframe(
            df[status_cols].rename(columns={"mes_exibicao": "Mês Ref."}),
            use_container_width=True,
            hide_index=True,
        )

    with tab_planilha:
        f_col1, f_col2, f_col3 = st.columns(3)
        with f_col1:
            opcoes_mes = ["Todos"] + list(dict.fromkeys(df["mes_exibicao"].tolist()))
            filtro_mes = st.selectbox("Filtrar por Mês", opcoes_mes)
        with f_col2:
            filtro_conc = st.selectbox("Filtrar por Concessionária", ["Todos"] + sorted(df["concessionaria"].dropna().unique().tolist()))
        with f_col3:
            filtro_status = st.selectbox("Filtrar por Status", ["Todos", "OK", "PENDENTE REVISÃO MANUAL"])

        df_filtrado = df.copy()
        if filtro_mes != "Todos":
            df_filtrado = df_filtrado[df_filtrado["mes_exibicao"] == filtro_mes]
        if filtro_conc != "Todos":
            df_filtrado = df_filtrado[df_filtrado["concessionaria"] == filtro_conc]
        if filtro_status != "Todos":
            df_filtrado = df_filtrado[df_filtrado["status"] == filtro_status]

        exibir_cols = [
            "mes_exibicao", "tipo_linha", "status", "unidade", "uc_formatada", "concessionaria",
            "vencimento", "kwh_medido", "kwh_cativo", "valor_cativo", "kwh_injetado",
            "valor_injetado", "outros_valores", "valor_total", "endereco", "arquivo", "observacao",
        ]
        st.dataframe(
            df_filtrado[exibir_cols].rename(columns={"mes_exibicao": "Mês Ref."}),
            use_container_width=True,
            hide_index=True,
        )

    with tab_pendencias:
        df_pend = df[df["status"] != "OK"]
        if df_pend.empty:
            st.success("Nenhuma pendência! Todas as contas foram lidas completamente.")
        else:
            st.info("As linhas abaixo já foram incluídas no Excel no mês correspondente com células em branco para digitação manual.")
            pend_cols = [
                "mes_exibicao", "concessionaria", "tipo_linha", "unidade", "uc_formatada",
                "kwh_cativo", "valor_cativo", "kwh_injetado", "valor_injetado",
                "valor_total", "arquivo", "observacao",
            ]
            st.dataframe(
                df_pend[pend_cols].rename(columns={"mes_exibicao": "Mês Ref."}),
                use_container_width=True,
                hide_index=True,
            )
