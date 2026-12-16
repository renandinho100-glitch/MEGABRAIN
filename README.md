# MEGABRAIN V1 — Streamlit

Protótipo inicial da plataforma interna de auditoria preventiva de contas médicas.

## Executar localmente

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Publicar

1. Crie um repositório **privado** no GitHub.
2. Envie os arquivos deste projeto.
3. Entre em https://share.streamlit.io/ e conecte sua conta GitHub.
4. Crie um app apontando para `streamlit_app.py`.
5. Configure segredos no painel do Streamlit, nunca no repositório.

## Arquitetura planejada

- Interface: Streamlit.
- Código e versionamento: GitHub.
- Hospedagem inicial/protótipo: Streamlit Community Cloud.
- Base administrativa: Excel Online, acessada por Microsoft Graph.
- Banco operacional futuro: PostgreSQL gerenciado.
- Arquivos: armazenamento privado apropriado, fora do GitHub.
- Auditoria: parser PDF/XML + regras determinísticas + IA com evidências.

## Limitações e segurança

O Streamlit Community Cloud hiberna apps sem tráfego por 12 horas. Portanto, não atende sozinho a um requisito rígido de disponibilidade contínua 24/7. Para operação permanente, será necessário escolher uma hospedagem Streamlit sempre ativa, mantendo o código no GitHub.

Este protótipo não possui autenticação, autorização por usuário, persistência, integração Excel, processamento real de PDF/XML ou motor de auditoria. Não usar com dados identificáveis de pacientes nem para decisões reais de faturamento.
