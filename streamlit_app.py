import streamlit as st
from datetime import datetime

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

with st.sidebar:
    st.markdown("# 🧠 MEGABRAIN")
    st.caption("Inteligência em Auditoria Médica")
    page = st.radio(
        "NAVEGAÇÃO",
        ["Dashboard", "Convênios", "Base de conhecimento", "Nova auditoria",
         "Histórico de auditorias", "Relatórios", "Administração"],
    )
    st.divider()
    st.caption("MEGABRAIN V1 • Protótipo")

if page == "Dashboard":
    st.markdown("""
    <div class="hero">
      <h1>Central de Auditoria Preventiva</h1>
      <p>Conhecimento contratual, análise de contas médicas e prevenção de glosas.</p>
    </div>
    """, unsafe_allow_html=True)
    st.subheader("Visão geral")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Convênios cadastrados", "—")
    c2.metric("Documentos na base", "—")
    c3.metric("Contas auditadas", "—")
    c4.metric("Apontamentos em aberto", "—")
    st.info("Os indicadores serão conectados ao banco de dados nas próximas etapas.")
    st.subheader("Fluxo de trabalho")
    a, b, c = st.columns(3)
    a.markdown("### 1. Alimentar a base\nContratos, aditivos, tabelas e manuais.")
    b.markdown("### 2. Enviar a conta\nPDF ou XML TISS para processamento.")
    c.markdown("### 3. Revisar resultados\nAchados fundamentados e validação humana.")

elif page == "Convênios":
    st.title("Convênios")
    st.write("Cadastro e manutenção das operadoras e dos produtos/plano.")
    with st.form("novo_convenio"):
        nome = st.text_input("Nome do convênio")
        identificador = st.text_input("Código interno (opcional)")
        ativo = st.selectbox("Situação", ["Ativo", "Inativo"])
        submitted = st.form_submit_button("Cadastrar (módulo em preparação)")
    if submitted:
        st.warning("O cadastro ainda não está conectado ao banco de dados.")

elif page == "Base de conhecimento":
    st.title("Base de conhecimento")
    st.write("Área para consultar a base de regras sincronizada com o Excel Online.")
    st.warning("A integração Microsoft Graph ainda será configurada.")
    st.markdown("""
    **Abas previstas na planilha**
    - Convênios e produtos
    - Contratos e vigências
    - Regras contratuais
    - Tabelas e valores
    - Autorizações e exigências
    - Documentos de origem
    - Histórico de glosas
    """)

elif page == "Nova auditoria":
    st.title("Nova auditoria")
    st.write("Envie uma conta para iniciar o fluxo de auditoria preventiva.")
    convenio = st.selectbox("Convênio", ["Selecione", "Unimed Belém", "Amil", "SulAmérica", "Outro"])
    arquivo = st.file_uploader("Arquivo da conta (PDF ou XML)", type=["pdf", "xml"])
    if arquivo:
        st.success(f"Arquivo recebido na sessão: {arquivo.name}")
        st.caption("Protótipo: o arquivo ainda não é armazenado nem analisado.")
    st.info("Na versão funcional, o sistema validará o convênio, a competência, o formato e a integridade do arquivo antes de enfileirar a auditoria.")

elif page == "Histórico de auditorias":
    st.title("Histórico de auditorias")
    st.write("Consulta das auditorias realizadas, seus status, revisões e responsáveis.")
    st.info("O histórico será habilitado após a criação do banco de dados.")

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
st.caption("MEGABRAIN V1 • Protótipo estrutural. Não utilizar para decisões de faturamento em produção.")
