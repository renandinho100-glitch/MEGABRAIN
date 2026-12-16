from datetime import datetime
from pathlib import Path
import pandas as pd
import streamlit as st

from brain_core import ContractBrain, EXPECTED_SHEETS, parse_xml_tiss_items

st.set_page_config(
    page_title="MEGABRAIN | Auditoria Inteligente",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .block-container {padding-top: 2rem; padding-bottom: 2rem;}
    [data-testid="stSidebar"] {background: #09264c;}
    [data-testid="stSidebar"] * {color: #f4f8fc !important;}
    .hero {background: linear-gradient(110deg,#09264c,#14558a); padding: 1.5rem 1.8rem;
           border-radius: 16px; color: white; margin-bottom: 1.2rem;}
    .hero p {color: #d4e6f5; margin-bottom: 0;}
    div[data-testid="stMetric"] {background:#fff; border:1px solid #e7edf4;
        padding:14px; border-radius:12px;}
</style>
""", unsafe_allow_html=True)


@st.cache_resource(ttl=600, show_spinner="Sincronizando cérebro com o Google Sheets...")
def load_brain_from_gsheets(spreadsheet_id: str, sa_info: dict) -> ContractBrain:
    return ContractBrain.from_gsheet_api(
        spreadsheet_id=spreadsheet_id,
        service_account_info=sa_info,
        label="Google Sheets (BaseContrato)",
    )


@st.cache_resource(show_spinner="Carregando arquivo local...")
def load_brain_from_bytes(file_bytes: bytes, label: str) -> ContractBrain:
    return ContractBrain.from_xlsx_bytes(file_bytes, label=label)


def get_active_brain() -> tuple[ContractBrain | None, str | None]:
    # 1. Prioridade total: Google Sheets configurado em st.secrets
    if "gsheets" in st.secrets and "gcp_service_account" in st.secrets:
        try:
            sheet_id = st.secrets["gsheets"]["spreadsheet_id"]
            sa_info = dict(st.secrets["gcp_service_account"])
            brain = load_brain_from_gsheets(sheet_id, sa_info)
            return brain, None
        except Exception as exc:
            return None, f"Erro ao conectar no Google Sheets: {exc}"

    # 2. Fallback opcional (upload manual ou arquivo no repositório)
    if "brain_bytes" in st.session_state and st.session_state["brain_bytes"]:
        return load_brain_from_bytes(
            st.session_state["brain_bytes"],
            st.session_state.get("brain_label", "BaseContrato.xlsx (upload)"),
        ), None

    local_xlsx = Path("BaseContrato.xlsx")
    if local_xlsx.exists():
        return load_brain_from_bytes(local_xlsx.read_bytes(), "BaseContrato.xlsx (repositório)"), None

    return None, None


with st.sidebar:
    st.markdown("# 🧠 MEGABRAIN")
    st.caption("Inteligência em Auditoria Médica")
    page = st.radio(
        "NAVEGAÇÃO",
        [
            "Dashboard",
            "Convênios",
            "Base de conhecimento",
            "Nova auditoria",
            "Histórico de auditorias",
            "Relatórios",
            "Administração",
        ],
    )
    st.divider()

    brain, conn_error = get_active_brain()

    if brain:
        counts = brain.get_summary_counts()
        st.success(f"Conectado • {counts['convenios']} convênios")
        st.caption(f"Fonte: {brain.source_label}")
        if st.button("🔄 Sincronizar Google Sheets", use_container_width=True):
            st.cache_resource.clear()
            st.rerun()
    else:
        if conn_error:
            st.error("Falha na conexão com o Google Sheets")
            st.caption(conn_error)
        else:
            st.warning("Aguardando configuração do Google Sheets nos Secrets")

    with st.expander("Fallback local (.xlsx opcional)"):
        base_upload = st.file_uploader("Upload manual (opcional)", type=["xlsx"], key="sidebar_base_xlsx")
        if base_upload is not None:
            st.session_state["brain_bytes"] = base_upload.getvalue()
            st.session_state["brain_label"] = base_upload.name
            st.rerun()

    st.divider()
    st.caption("MEGABRAIN V1 • Auditoria Preventiva")


if page == "Dashboard":
    st.markdown("""
    <div class="hero">
      <h1>Central de Auditoria Preventiva</h1>
      <p>Conhecimento contratual sincronizado com o Google Sheets e auditoria item por item.</p>
    </div>
    """, unsafe_allow_html=True)

    st.subheader("Visão geral")
    c1, c2, c3, c4 = st.columns(4)
    if brain:
        counts = brain.get_summary_counts()
        c1.metric("Convênios cadastrados", counts["convenios"])
        c2.metric("Abas da base ativas", f"{counts['abas_carregadas']}/{counts['abas_esperadas']}")
        c3.metric("Regras/itens indexados", counts["regras_indexadas"])
        c4.metric("Apontamentos em aberto", "—")
    else:
        c1.metric("Convênios cadastrados", "—")
        c2.metric("Abas da base ativas", f"0/{len(EXPECTED_SHEETS)}")
        c3.metric("Regras/itens indexados", "—")
        c4.metric("Apontamentos em aberto", "—")
        st.info("Configure `gsheets` e `gcp_service_account` nos **Secrets** do Streamlit Cloud para puxar direto do Google Sheets.")

    st.subheader("Fluxo de trabalho")
    a, b, c = st.columns(3)
    a.markdown("### 1. Base sincronizada\nLeitura direta da planilha BaseContrato no Google Sheets.")
    b.markdown("### 2. Enviar a conta\nXML TISS ou itens da conta para conferência item por item.")
    c.markdown("### 3. Revisar resultados\nApontamentos de risco fundamentados para decisão da equipe.")


elif page == "Convênios":
    st.title("Convênios")
    st.write("Operadoras, registros ANS, vigências, status e objetos contratuais carregados do Google Sheets.")

    if not brain:
        st.warning("Conecte o Google Sheets nos Secrets para visualizar os convênios.")
    else:
        df_c = pd.DataFrame(brain.contracts)
        if not df_c.empty:
            cols_show = [
                "convenio",
                "codigos_sistema_raw",
                "registro_ans",
                "vigencia_contrato",
                "renovacao_tabela",
                "status",
                "acomodacao",
                "urgencia_emergencia",
            ]
            cols_exist = [c for c in cols_show if c in df_c.columns]
            st.dataframe(df_c[cols_exist], use_container_width=True, hide_index=True)

            selecionado = st.selectbox("Inspecionar detalhes do convênio", [""] + [c["convenio"] for c in brain.contracts])
            if selecionado:
                det = next((c for c in brain.contracts if c["convenio"] == selecionado), None)
                if det:
                    st.json(det)


elif page == "Base de conhecimento":
    st.title("Base de conhecimento")
    st.write("Consulta das regras, valores, pacotes e tabelas puxados diretamente do Google Sheets.")

    if not brain:
        st.warning("Conecte o Google Sheets nos Secrets para consultar a base.")
    else:
        col_f1, col_f2, col_f3 = st.columns(3)
        conv_sel = col_f1.selectbox("Convênio", ["Todos"] + brain.convenios)
        aba_sel = col_f2.selectbox("Aba da planilha", ["Todas"] + list(brain.raw_sheets.keys()))
        busca_txt = col_f3.text_input("Filtrar por item, código ou regra")

        rows_view = []
        target_convs = brain.convenios if conv_sel == "Todos" else [conv_sel]
        for cname in target_convs:
            entry = brain.resolve_convenio(cname)
            if not entry:
                continue
            for it in entry["itens"]:
                if aba_sel != "Todas" and it["aba"] != aba_sel:
                    continue
                ref_raw = str(it["info"].get("raw") or "")
                blob = f"{it['item']} {' '.join(it['codigos_tuss'])} {ref_raw}".lower()
                if busca_txt and busca_txt.strip().lower() not in blob:
                    continue
                rows_view.append({
                    "Convênio": entry["nome"],
                    "Aba": it["aba"],
                    "Item / Regra": it["item"],
                    "Códigos": ", ".join(it["codigos_tuss"]),
                    "Referência na Base": ref_raw,
                    "Tipo": it["info"].get("kind"),
                })

        st.caption(f"Exibindo {len(rows_view)} registros da base.")
        if rows_view:
            st.dataframe(pd.DataFrame(rows_view), use_container_width=True, hide_index=True)


elif page == "Nova auditoria":
    st.title("Nova auditoria")
    st.write("Envie a conta e cruze **item por item** contra a base contratual do convênio selecionado.")

    if not brain:
        st.warning("Conecte o Google Sheets nos Secrets primeiro para o motor cruzar os itens.")
    else:
        c_top1, c_top2 = st.columns([2, 1])
        convenio = c_top1.selectbox("Convênio da conta", brain.convenios if brain.convenios else ["Outro"])
        arquivo = c_top2.file_uploader("Arquivo da conta (XML TISS ou CSV/XLSX)", type=["xml", "csv", "xlsx"])

        itens_conta: list[dict] = []
        if arquivo is not None:
            nome_arq = arquivo.name.lower()
            if nome_arq.endswith(".xml"):
                itens_conta = parse_xml_tiss_items(arquivo.getvalue())
                if not itens_conta:
                    st.info("XML recebido, mas não foram encontrados nós de itens/procedimentos no padrão testado. Você pode adicionar/editar itens na tabela abaixo.")
            elif nome_arq.endswith(".csv"):
                df_up = pd.read_csv(arquivo)
                for _, r in df_up.iterrows():
                    itens_conta.append({
                        "codigo": str(r.get("codigo", "") or ""),
                        "descricao": str(r.get("descricao", "") or ""),
                        "quantidade": float(r.get("quantidade", 1) or 1),
                        "valor_unitario": float(r["valor_unitario"]) if "valor_unitario" in r and pd.notna(r["valor_unitario"]) else None,
                    })
            elif nome_arq.endswith(".xlsx"):
                df_up = pd.read_excel(arquivo)
                for _, r in df_up.iterrows():
                    itens_conta.append({
                        "codigo": str(r.get("codigo", "") or ""),
                        "descricao": str(r.get("descricao", "") or ""),
                        "quantidade": float(r.get("quantidade", 1) or 1),
                        "valor_unitario": float(r["valor_unitario"]) if "valor_unitario" in r and pd.notna(r["valor_unitario"]) else None,
                    })

        if not itens_conta:
            itens_conta = [
                {"codigo": "40101010", "descricao": "ECG CONVENCIONAL DE ATÉ 12 DERIVAÇÕES", "quantidade": 1.0, "valor_unitario": 25.00},
                {"codigo": "", "descricao": "Apartamento", "quantidade": 2.0, "valor_unitario": 350.00},
                {"codigo": "", "descricao": "Materiais comuns", "quantidade": 1.0, "valor_unitario": 80.00},
            ]

        st.subheader("Itens da conta para conferência item por item")
        df_itens_edit = st.data_editor(
            pd.DataFrame(itens_conta),
            num_rows="dynamic",
            use_container_width=True,
            key="editor_itens_conta",
        )

        if st.button("Executar auditoria item por item", type="primary"):
            resultados = []
            for _, row in df_itens_edit.iterrows():
                cod = str(row.get("codigo") or "").strip()
                desc = str(row.get("descricao") or "").strip()
                if not cod and not desc:
                    continue
                val_u = row.get("valor_unitario")
                val_num = float(val_u) if val_u is not None and pd.notna(val_u) and str(val_u) != "" else None
                res = brain.match_item(
                    convenio_query=convenio,
                    codigo=cod,
                    descricao=desc,
                    valor_cobrado=val_num,
                )
                resultados.append({
                    "Código": cod,
                    "Item da Conta": desc,
                    "Valor Cobrado (Unit.)": val_num,
                    "Referência na Base": res["referencia"] or "—",
                    "Status": res["status"],
                    "Risco": res["risco"],
                    "Impacto Estimado (R$)": round(float(res["impacto_estimado"] or 0.0), 2),
                    "Parecer / Motivo": res["motivo"],
                })

            if resultados:
                df_res = pd.DataFrame(resultados)
                m1, m2, m3 = st.columns(3)
                m1.metric("Itens analisados", len(df_res))
                m2.metric("Apontamentos de atenção/risco", int((df_res["Risco"] != "BAIXO").sum()))
                m3.metric("Impacto financeiro estimado", f"R$ {df_res['Impacto Estimado (R$)'].sum():,.2f}")
                st.dataframe(df_res, use_container_width=True, hide_index=True)


elif page == "Histórico de auditorias":
    st.title("Histórico de auditorias")
    st.write("Consulta das auditorias realizadas, seus status, revisões e responsáveis.")
    st.info("O histórico persistente será conectado ao banco de dados nas próximas etapas.")


elif page == "Relatórios":
    st.title("Relatórios")
    st.write("Relatórios por conta, convênio, competência, categoria de achado e impacto financeiro.")
    st.info("Os relatórios serão alimentados pelos resultados validados das auditorias.")


else:
    st.title("Administração")
    st.write("Usuários, perfis, permissões, integrações e parâmetros do sistema.")
    st.warning("Não inserir dados reais de pacientes neste protótipo.")
    st.caption(f"Ambiente de protótipo • {datetime.now().strftime('%d/%m/%Y')}")

st.divider()
st.caption("MEGABRAIN V1 • Auditoria preventiva baseada em risco. A decisão final é da equipe de auditoria.")
