import io
import os
import re
import base64
import tempfile
import urllib.parse
import json
import urllib.error
import urllib.request
import pandas as pd
import streamlit as st
import textwrap
import streamlit.components.v1 as components
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from extrator_cnis import extrair_cnis_v5
from gerador_pdf import criar_pdf_executivo
from supabase import create_client, Client
from auth_supabase import (
    renderizar_painel_acesso,
    gerar_link_checkout_personalizado,
    registrar_uso_credito_avulso,
    enviar_email_recuperacao,
    verificar_codigo_otp_recuperacao,
    atualizar_nova_senha,
    get_supabase,
    _obter_credenciais_supabase,
)


def _achar_logo_oficial():
    for nome in ["Logo.png", "logo.png", "LOGO.PNG", "Logo.jpg", "logo.jpg"]:
        if os.path.exists(nome):
            return nome
    return None


@st.cache_data
def _gerar_bytes_logo_transparente():
    logo_path = _achar_logo_oficial()
    if not logo_path:
        return None
    try:
        from PIL import Image
        with Image.open(logo_path) as img:
            rgba = img.convert("RGBA")
            r0, g0, b0, _ = rgba.getpixel((2, 2))
            novos = [
                (r, g, b, 0) if (abs(r - r0) < 25 and abs(g - g0) < 25 and abs(b - b0) < 25) else (r, g, b, a)
                for r, g, b, a in rgba.getdata()
            ]
            rgba.putdata(novos)
            buf = io.BytesIO()
            rgba.save(buf, format="PNG")
            return buf.getvalue()
    except Exception:
        with open(logo_path, "rb") as f:
            return f.read()


def aplicar_logo_todas_abas_excel(buffer_excel):
    buffer_excel.seek(0)
    wb = load_workbook(buffer_excel)
    bytes_logo_transp = _gerar_bytes_logo_transparente()

    fill_azul = PatternFill(start_color="0F293A", end_color="0F293A", fill_type="solid")
    borda_dourada = Border(bottom=Side(style="medium", color="C59B27"))
    font_titulo = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_subtitulo = Font(name="Calibri", size=9.5, bold=True, color="C59B27")
    font_contato = Font(name="Calibri", size=8.5, italic=True, color="E2E8F0")

    mapa_acentuacao = {
        "Parecer_Tecnico_Completo": "Parecer Técnico Completo",
        "Metrica_Financeira": "Métrica Financeira",
        "Valor_Estimado": "Valor Estimado",
        "Nome_Empresa": "Nome da Empresa",
        "CNPJ_Codigo": "CNPJ / Código",
        "Tipo_Filiacao": "Tipo de Filiação",
        "Data_Inicio": "Data de Início",
        "Data_Fim": "Data de Saída",
        "Status_Auditoria": "Status da Auditoria",
        "Plano_Acao_INSS": "Plano de Ação no INSS",
        "Ultima_Remuneracao": "Última Remuneração",
        "Dias_Brutos": "Dias Brutos",
        "Dias_Liquidos": "Dias Líquidos",
        "Periodo_Concomitante": "Período Concomitante",
        "Criterio_Legal": "Critério Legal",
        "Situacao_Atual": "Situação Atual",
        "Tempo_Exigido": "Tempo Exigido",
        "Tempo_Faltante": "Tempo Faltante",
        "Observacao_Tecnica": "Observação Técnica",
    }

    for idx_aba, ws in enumerate(wb.worksheets):
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
            for cell in row:
                if isinstance(cell.value, str):
                    val = cell.value.strip()
                    if val in mapa_acentuacao:
                        cell.value = mapa_acentuacao[val]
                    elif "_" in val and not val.startswith("http"):
                        cell.value = val.replace("_", " ")

        ws.insert_rows(1, amount=3)
        ws.row_dimensions[1].height = 20
        ws.row_dimensions[2].height = 17
        ws.row_dimensions[3].height = 16
        if idx_aba == 0:
            ws.row_dimensions[4].height = 34
        if (ws.column_dimensions["A"].width or 0) < 12:
            ws.column_dimensions["A"].width = 12

        max_col = max(ws.max_column, 8)
        for r in range(1, 4):
            for c in range(1, max_col + 1):
                cel = ws.cell(row=r, column=c)
                cel.fill = fill_azul
                if r == 3:
                    cel.border = borda_dourada

        ws["B1"] = "INTELIGÊNCIA PREVIDENCIÁRIA & AUDITORIA"
        ws["B1"].font = font_titulo
        ws["B1"].alignment = Alignment(vertical="center", horizontal="left")

        ws["B2"] = f"DOSSIÊ TÉCNICO DE AUDITORIA — ABA: {ws.title.upper()}"
        ws["B2"].font = font_subtitulo
        ws["B2"].alignment = Alignment(vertical="center", horizontal="left")

        ws["B3"] = "WhatsApp: +55 21 96880-7955  |  E-mail: inteligenciaprevidenciariaaudi@gmail.com"
        ws["B3"].font = font_contato
        ws["B3"].alignment = Alignment(vertical="center", horizontal="left")

        if bytes_logo_transp:
            img = XLImage(io.BytesIO(bytes_logo_transp))
            img.width = 58
            img.height = 58
            ws.add_image(img, "A1")

        for col_letter in ["B", "C", "D", "E", "F", "G", "H"]:
            dim = ws.column_dimensions[col_letter]
            atual = dim.width or 14
            if col_letter == "B":
                dim.width = max(atual, 48)
            elif col_letter == "C":
                dim.width = max(atual, 78)
            else:
                dim.width = max(atual, 26)

        for r_idx in range(4, ws.max_row + 1):
            maior_linhas = 1
            for c_idx in range(1, ws.max_column + 1):
                cel = ws.cell(row=r_idx, column=c_idx)
                if isinstance(cel.value, str) and cel.value.strip():
                    cel.alignment = Alignment(
                        horizontal="left",
                        vertical="center",
                        wrap_text=True,
                    )
                    col_l = ws.cell(row=4, column=c_idx).column_letter
                    larg_c = ws.column_dimensions[col_l].width or 20
                    chars_por_linha = max(int(larg_c * 0.92), 14)
                    linhas_cel = sum(
                        max((len(p) + chars_por_linha - 1) // chars_por_linha, 1)
                        for p in cel.value.split("\n")
                    )
                    if linhas_cel > maior_linhas:
                        maior_linhas = linhas_cel
            altura_base = 34 if r_idx == 4 else 18
            altura_calc = max(altura_base, maior_linhas * 14.5 + 6)
            if (ws.row_dimensions[r_idx].height or 0) < altura_calc:
                ws.row_dimensions[r_idx].height = altura_calc

        ws.freeze_panes = "A5"

        if idx_aba == 0:
            linha_ini = ws.max_row + 3
            linha_fim = linha_ini + 2
            ws.merge_cells(start_row=linha_ini, start_column=3, end_row=linha_fim, end_column=6)

            cel_dica = ws.cell(row=linha_ini, column=3)
            cel_dica.value = (
                "💡 DICA DE NAVEGAÇÃO: Esta planilha possui ABAS COLORIDAS na barra inferior "
                "(CNIS Extraído, Tempo Líquido + Simulações, Especial, PCD, Valor RMI e Parecer Final). Clique nas 6 guias lá embaixo para ver seu dossiê completo!"
            )
            cel_dica.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
            cel_dica.font = Font(name="Calibri", size=11, bold=True, color="92400E")
            cel_dica.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            borda_ouro = Side(style="medium", color="C59B27")
            for r_dica in range(linha_ini, linha_fim + 1):
                ws.row_dimensions[r_dica].height = 20
                for c_dica in range(3, 7):
                    ws.cell(row=r_dica, column=c_dica).border = Border(
                        left=borda_ouro if c_dica == 3 else None,
                        right=borda_ouro if c_dica == 6 else None,
                        top=borda_ouro if r_dica == linha_ini else None,
                        bottom=borda_ouro if r_dica == linha_fim else None,
                    )

    saida_final = io.BytesIO()
    wb.save(saida_final)
    saida_final.seek(0)
    return saida_final.getvalue()


ROTULOS_COLUNAS_DOSSIE = {
    "Seq": "Seq.",
    "Nome_Empresa": "Nome da Empresa",
    "CNPJ_Codigo": "CNPJ / Código",
    "Tipo_Filiacao": "Tipo de Filiação",
    "Data_Admissao": "Data de Admissão",
    "Data_Fim": "Data de Saída",
    "Data_Demissao": "Data de Saída",
    "Ultima_Remuneracao": "Última Remuneração",
    "Ultima_Remun": "Última Remuneração",
    "Dias_Brutos": "Dias Brutos",
    "Dias_Totais": "Dias Totais",
    "Dias_Liquidos": "Dias Líquidos",
    "Dias_Pre_Reforma_2019": "Dias Pré-Reforma (2019)",
    "Periodo_Concomitante": "Período Concomitante",
    "Potencial_Especial": "Potencial Especial",
    "Status_Auditoria": "Status da Auditoria",
    "Plano_Acao_INSS": "Plano de Ação no INSS",
    "Modalidade": "Modalidade",
    "Tempo_Exigido": "Tempo Exigido",
    "Tempo_Faltante": "Tempo Faltante",
    "Falta_Hoje_Tempo_Comum": "Falta Hoje (Tempo Comum)",
    "Falta_Hoje_Com_Bonus_PPP": "Falta Hoje (Com Bônus PPP)",
    "Criterio_Legal": "Critério Legal",
    "Situacao_Atual": "Situação Atual",
    "Observacao_Tecnica": "Observação Técnica",
    "Metrica_Financeira": "Métrica Financeira",
    "Valor_Estimado": "Valor Estimado",
    "Empresa": "Empresa",
    "Periodo": "Período",
    "Dias_Ate_13_11_2019": "Dias até 13/11/2019",
    "Fator_Conversao": "Fator de Conversão",
    "Dias_Extras_Ganhos_Com_PPP": "Dias Extras (PPP)",
    "Auditoria_Recolhimento_Risco_GILRAT": "Auditoria GILRAT / Risco",
    "--- SIMULAÇÕES POR MODALIDADE DE APOSENTADORIA ---": "Simulação por Modalidade",
    "Unnamed: 5": "Base Legal",
    "Unnamed: 6": "Projeção de Tempo",
    "Unnamed: 7": "Valor Estimado (RMI)",
}


def _formatar_nome_coluna_dossie(col: str) -> str:
    chave = str(col).strip()
    if chave in ROTULOS_COLUNAS_DOSSIE:
        return ROTULOS_COLUNAS_DOSSIE[chave]
    if chave.startswith("Unnamed:"):
        return "Detalhe"
    return chave.replace("_", " ")


def _renderizar_tabela_dossie(df: pd.DataFrame, titulo_secao: str, subtitulo_secao: str):
    if df is None or df.empty:
        st.info("Nenhum registro encontrado para esta seção.")
        return

    df_limpo = df.copy()
    df_limpo = df_limpo.dropna(how="all")
    df_limpo.columns = [_formatar_nome_coluna_dossie(c) for c in df_limpo.columns]

    def _estilizar_linha(row):
        texto_linha = " ".join(str(v) for v in row.values if pd.notna(v)).upper()
        if any(p in texto_linha for p in ["ERRO CRÍTICO", "ERRO", "PENDÊNCIA", "PENDENCIA", "ATENÇÃO", "ATENCAO"]):
            bg = "#FEF2F2"
            fg = "#991B1B"
        elif "VÍNCULO ATIVO" in texto_linha or "VINCULO ATIVO" in texto_linha or "INFO:" in texto_linha:
            bg = "#FFFDF5"
            fg = "#78550A"
        else:
            bg = "#FFFFFF" if row.name % 2 == 0 else "#FCFBF7"
            fg = "#1E293B"
        return [f"background-color: {bg}; color: {fg}; border-color: #E8DEC0;" for _ in row]

    styler = (
        df_limpo.style
        .apply(_estilizar_linha, axis=1)
        .set_table_styles([
            {
                "selector": "th",
                "props": [
                    ("background-color", "#F8F1DC"),
                    ("color", "#3A2C0A"),
                    ("font-weight", "700"),
                    ("border-bottom", "2px solid #C59B27"),
                    ("border-right", "1px solid #E8DEC0"),
                    ("text-align", "left"),
                    ("padding", "8px 10px"),
                    ("font-size", "0.84rem"),
                ],
            },
            {
                "selector": "td",
                "props": [
                    ("padding", "7px 10px"),
                    ("font-size", "0.83rem"),
                    ("line-height", "1.35"),
                ],
            },
        ])
    )

    st.markdown(
        f'<div style="background:#FFFDF5; border:1px solid #E5D39B; border-left:4px solid #C59B27; '
        f'border-radius:8px; padding:0.65rem 0.9rem; margin:0.45rem 0 0.65rem 0;">'
        f'<div style="font-size:0.92rem; font-weight:700; color:#3A2C0A;">{titulo_secao}</div>'
        f'<div style="font-size:0.79rem; color:#57534E; margin-top:2px;">{subtitulo_secao}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )
    st.dataframe(styler, use_container_width=True, hide_index=True)


def _primeiro_nome_empresa(nome_empresa: str) -> str:
    if not nome_empresa:
        return "Vínculo identificado"
    limpo = re.sub(r"[^A-Za-zÀ-ÿ0-9\s]", " ", str(nome_empresa).upper()).strip()
    ignorar = {
        "CIA", "COMPANHIA", "GRUPO", "INSTITUICAO", "INSTITUIÇÃO",
        "ASSOCIACAO", "ASSOCIAÇÃO", "FUNDACAO", "FUNDAÇÃO", "CONDOMINIO", "CONDOMÍNIO",
    }
    palavras = [p for p in limpo.split() if p not in ignorar]
    if not palavras:
        return "Vínculo identificado"
    return palavras[0].capitalize()


def _formatar_faixa_tempo_previa(tempo_texto: str) -> str:
    m_anos = re.search(r"(\d+)\s*ano", str(tempo_texto).lower())
    if not m_anos:
        return "Faixa identificada no CNIS"
    anos = int(m_anos.group(1))
    if anos < 1:
        return "Menos de 1 ano"
    inicio = (anos // 3) * 3
    fim = inicio + 3
    return f"Entre {inicio} e {fim} anos"


def _extrair_simulacoes_de_df_res(df_res: pd.DataFrame) -> list[dict]:
    simulacoes = []
    if df_res is None or df_res.empty or "Indicador" not in df_res.columns or "Valor" not in df_res.columns:
        return simulacoes
    for _, row in df_res.iterrows():
        ind = str(row.get("Indicador", "")).strip()
        if ind.startswith("Simulação —") or ind.startswith("Simulacao —"):
            mod = ind.split("—", 1)[1].strip()
            val_txt = str(row.get("Valor", ""))
            partes = [p.strip() for p in val_txt.split("|")]
            t_est = next((p.split(":", 1)[1].strip() for p in partes if p.startswith("Projeção:")), "-")
            v_est = next((p.split(":", 1)[1].strip() for p in partes if p.startswith("Valor estimado:")), "-")
            f_est = next((p.split(":", 1)[1].strip() for p in partes if p.startswith("O que falta:")), "-")
            simulacoes.append({
                "Modalidade": mod,
                "Tempo_Estimado": t_est,
                "Estimativa_Valor": v_est,
                "Pendencias_Criticas": f_est,
            })
    return simulacoes


def _obter_gemini_api_key() -> str:
    chave = ""
    try:
        if "GEMINI_API_KEY" in st.secrets:
            chave = str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        chave = ""
    if not chave:
        chave = str(os.environ.get("GEMINI_API_KEY", "")).strip()
    return chave


def _parece_pedido_calculo_ou_extrato(texto: str) -> bool:
    t = (texto or "").strip().lower()
    if len(t) > 650:
        return True
    gatilhos_extrato = [
        "seq.", "nit:", "código emp.", "remunerações", "indicadores",
        "data início", "data fim", "últ. remun.", "vínculos e contribuições",
    ]
    if sum(1 for g in gatilhos_extrato if g in t) >= 2:
        return True
    pedidos_servico = [
        "faça um levantamento", "fazer um levantamento", "faz um levantamento",
        "audite meu cnis", "auditar meu cnis", "analise meu cnis", "analisar meu cnis",
        "calcule meu tempo", "calcular meu tempo", "quanto tempo eu tenho",
        "quanto vou receber", "calcule minha aposentadoria", "calcular minha aposentadoria",
        "calcule minha rmi", "calcular minha rmi", "simule minha aposentadoria",
    ]
    return any(p in t for p in pedidos_servico)


def _responder_duvida_inss(pergunta: str, historico: list[dict] | None = None) -> str:
    if _parece_pedido_calculo_ou_extrato(pergunta):
        return (
            "Esse tipo de levantamento, contagem de tempo líquido ou cálculo de valor (RMI) "
            "não é feito aqui no chat — ele exige as regras determinísticas do motor oficial da página.\n\n"
            "Para fazer isso com precisão:\n"
            "1. Envie o **PDF oficial do seu CNIS** no campo de upload acima para ver o diagnóstico gratuito.\n"
            "2. Para liberar o plano de ação completo, cálculo desde 1994, Especial, PCD e os arquivos **PDF + Excel**, "
            "crie sua conta na **Área do Assinante** e escolha um dos planos do site."
        )

    api_key = _obter_gemini_api_key()
    if not api_key:
        return "⚠️ Chave GEMINI_API_KEY não configurada nos Secrets do Streamlit Cloud."

    instrucoes = (
        "Você é o assistente conversacional do site Inteligência Previdenciária & Auditoria. "
        "Converse em português do Brasil de forma natural, humana, direta e acolhedora — como um diálogo entre duas pessoas, "
        "sem respostas engessadas ou listas gigantes desnecessárias.\n"
        "REGRAS RÍGIDAS DE ESCOPO (NUNCA QUEBRE):\n"
        "1. Responda apenas dúvidas conceituais sobre INSS, significado de siglas/indicadores do CNIS (ex.: PREC-MENOR-MIN, PEXT, IEAN), "
        "regras gerais (tempo comum, especial, PCD LC 142/2013) e como baixar o extrato no Meu INSS.\n"
        "2. NUNCA faça levantamento de vínculos, contagem de tempo de contribuição, análise de trechos do extrato do usuário "
        "nem cálculo/estimativa de valor de benefício (RMI) — esses são serviços exclusivos do motor pago do site.\n"
        "3. Se o usuário pedir levantamento, análise do próprio CNIS ou cálculo de benefício, recuse com educação e oriente "
        "a enviar o PDF do CNIS no campo de upload da página e adquirir o Dossiê Completo ou Passe na Área do Assinante.\n"
        "4. Nunca substitua aconselhamento jurídico formal nem o atendimento oficial do INSS."
    )

    contexto_conversa = ""
    if historico:
        ultimas = historico[-6:]
        linhas = []
        for m in ultimas:
            papel = "Usuário" if m.get("role") == "user" else "Gemini"
            conteudo = str(m.get("content", "")).strip()
            if conteudo:
                linhas.append(f"{papel}: {conteudo}")
        if linhas:
            contexto_conversa = "Histórico recente da conversa:\n" + "\n".join(linhas) + "\n\n"

    prompt = f"{instrucoes}\n\n{contexto_conversa}Usuário: {pergunta}\nGemini:"

    try:
        from google import genai

        client = genai.Client(api_key=api_key)
        response = client.models.generate_content(
            model="gemini-3.8-flash",
            contents=prompt,
        )
        texto = getattr(response, "text", None)
        if texto and texto.strip():
            return texto.strip()
    except Exception:
        pass

    url = (
        "https://generativelanguage.googleapis.com/v1beta/"
        "models/gemini-3.8-flash:generateContent"
    )
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt}
                ]
            }
        ]
    }
    req = urllib.request.Request(
        url=url,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "x-goog-api-key": api_key,
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            candidatos = dados.get("candidates", [])
            if candidatos:
                partes = candidatos[0].get("content", {}).get("parts", [])
                texto_rest = "".join(p.get("text", "") for p in partes if "text" in p).strip()
                if texto_rest:
                    return texto_rest
        return "⚠️ A API do Gemini não devolveu texto na resposta."
    except urllib.error.HTTPError as e:
        detalhe = e.read().decode("utf-8", errors="ignore")
        return f"⚠️ Erro HTTP {e.code} na Gemini API: {detalhe}"
    except Exception as e:
        return f"⚠️ Falha ao consultar a Gemini API: {e}"


LOGO_SITE = _achar_logo_oficial()

st.set_page_config(
    page_title="Inteligência Previdenciária & Auditoria - Análise Detalhada do CNIS",
    page_icon=LOGO_SITE if LOGO_SITE else "⚖️",
    layout="wide",
    initial_sidebar_state="expanded"
)

URL_DOMINIO_PRINCIPAL = "https://inteligenciaprevidenciaria.com.br/"
URL_APP = "https://inteligenciaprevidenciaria.com.br"

query_params = st.query_params
access_token_url = query_params.get("access_token")
refresh_token_url = query_params.get("refresh_token")
token_hash = query_params.get("token_hash")
tipo_param = (query_params.get("type") or "").lower()
codigo_auth = query_params.get("code")


def _guardar_sessao_recuperacao(res):
    sess_obj = getattr(res, "session", None)
    user_obj = getattr(res, "user", None)
    if sess_obj:
        st.session_state["user_session"] = sess_obj
        acc_tok = getattr(sess_obj, "access_token", None)
        ref_tok = getattr(sess_obj, "refresh_token", None)
        if isinstance(sess_obj, dict):
            acc_tok = acc_tok or sess_obj.get("access_token")
            ref_tok = ref_tok or sess_obj.get("refresh_token")
        if acc_tok:
            st.session_state["recovery_access_token"] = acc_tok
        if ref_tok:
            st.session_state["recovery_refresh_token"] = ref_tok
    if user_obj:
        st.session_state["user_email"] = getattr(user_obj, "email", st.session_state.get("user_email", ""))
        st.session_state["user_id"] = getattr(user_obj, "id", st.session_state.get("user_id", ""))
    st.session_state["modo_redefinir_senha"] = True


if access_token_url and (tipo_param == "recovery" or not tipo_param):
    try:
        client = get_supabase()
        res = client.auth.set_session(access_token_url, refresh_token_url or "")
        st.session_state["recovery_access_token"] = access_token_url
        if refresh_token_url:
            st.session_state["recovery_refresh_token"] = refresh_token_url
        _guardar_sessao_recuperacao(res)
        st.query_params.clear()
        st.rerun()
    except Exception:
        st.query_params.clear()
elif token_hash and (tipo_param == "recovery" or not tipo_param):
    try:
        client = get_supabase()
        res = client.auth.verify_otp({"token_hash": token_hash, "type": "recovery"})
        _guardar_sessao_recuperacao(res)
        st.query_params.clear()
        st.rerun()
    except Exception:
        st.query_params.clear()
elif codigo_auth:
    try:
        client = get_supabase()
        res = client.auth.exchange_code_for_session({"auth_code": codigo_auth})
        _guardar_sessao_recuperacao(res)
        st.query_params.clear()
        st.rerun()
    except Exception:
        st.query_params.clear()

if st.session_state.get("modo_redefinir_senha"):
    st.subheader("🔑 Criar Nova Senha")
    st.caption("Sua conta e seu histórico de pagamentos/créditos permanecem preservados.")

    with st.form("form_criar_nova_senha", clear_on_submit=False):
        nova_senha = st.text_input(
            "Digite sua nova senha (mínimo 6 caracteres)",
            type="password",
            key="nova_senha_input",
        )
        confirmar_senha = st.text_input(
            "Confirme sua nova senha",
            type="password",
            key="conf_senha_input",
        )
        enviou_nova_senha = st.form_submit_button("Salvar Nova Senha", type="primary")

    if enviou_nova_senha:
        senha_limpa = (nova_senha or "").strip()
        conf_limpa = (confirmar_senha or "").strip()
        if len(senha_limpa) < 6:
            st.warning("A senha deve ter pelo menos 6 caracteres.")
        elif senha_limpa != conf_limpa:
            st.warning("As senhas não coincidem.")
        else:
            acc_tok = st.session_state.get("recovery_access_token")
            ref_tok = st.session_state.get("recovery_refresh_token", "")
            if acc_tok:
                try:
                    get_supabase().auth.set_session(acc_tok, ref_tok)
                except Exception:
                    pass
            sucesso, msg = atualizar_nova_senha(senha_limpa)
            if sucesso:
                st.success(msg)
                st.session_state["modo_redefinir_senha"] = False
                st.session_state.pop("recovery_access_token", None)
                st.session_state.pop("recovery_refresh_token", None)
                st.rerun()
            else:
                st.error(msg)

    if st.button("Voltar ao início", key="btn_voltar_redefinir"):
        st.session_state["modo_redefinir_senha"] = False
        st.session_state.pop("recovery_access_token", None)
        st.session_state.pop("recovery_refresh_token", None)
        st.rerun()
    st.stop()


def _renderizar_bloco_esqueci_senha(sufixo_key: str):
    url_base = globals().get("URL_APP", "https://inteligenciaprevidenciaria.com.br")
    with st.expander("Esqueci minha senha", expanded=False):
        email_rec = st.text_input(
            "Digite o e-mail cadastrado",
            placeholder="seu@email.com",
            key=f"email_recuperacao_{sufixo_key}",
        )
        if st.button("Enviar código de recuperação", use_container_width=True, key=f"btn_enviar_recuperacao_{sufixo_key}"):
            if email_rec.strip():
                ok, mensagem = enviar_email_recuperacao(email_rec.strip(), url_base)
                if ok:
                    st.success(mensagem)
                else:
                    st.error(mensagem)
            else:
                st.warning("Por favor, digite seu e-mail.")

        st.markdown("---")
        codigo_otp = st.text_input(
            "Código recebido por e-mail",
            placeholder="Digite o código recebido",
            key=f"codigo_otp_{sufixo_key}",
        )
        if st.button("Validar código e trocar senha", use_container_width=True, key=f"btn_validar_otp_{sufixo_key}"):
            ok_otp, msg_otp = verificar_codigo_otp_recuperacao(email_rec.strip(), codigo_otp.strip())
            if ok_otp:
                st.session_state["modo_redefinir_senha"] = True
                st.rerun()
            else:
                st.error(msg_otp)


PLANOS = {
    "AVULSO": {
        "titulo": "Dossiê Avulso - Auditoria CNIS",
        "valor": 19.90,
    },
    "PASSE_7D": {
        "titulo": "Passe 7 Dias - Auditoria CNIS",
        "valor": 39.90,
    },
    "PASSE_30D": {
        "titulo": "Passe 30 Dias - Auditoria CNIS",
        "valor": 69.90,
    },
}


@st.cache_data(ttl=1800, show_spinner=False)
def criar_preferencia_checkout(plano_id: str, email_usuario: str) -> str:
    if plano_id not in PLANOS:
        raise ValueError(f"Plano inválido: {plano_id}")

    plano_info = PLANOS[plano_id]
    valor = plano_info["valor"]
    titulo = plano_info["titulo"]

    access_token = str(st.secrets["MERCADOPAGO_ACCESS_TOKEN"]).strip()
    base_url = str(st.secrets.get("APP_BASE_URL", "https://inteligenciaprevidenciaria.com.br")).strip().rstrip("/")
    webhook_url = str(
        st.secrets.get(
            "MERCADOPAGO_WEBHOOK_URL",
            "https://lcvwzgbyztzxrambotaw.supabase.co/functions/v1/webhook-mercadopago",
        )
    ).strip()

    preference_data = {
        "items": [
            {
                "id": plano_id,
                "title": titulo,
                "quantity": 1,
                "currency_id": "BRL",
                "unit_price": valor,
            }
        ],
        "payer": {
            "email": email_usuario,
        },
        "notification_url": webhook_url,
        "back_urls": {
            "success": f"{base_url}/?pagamento=aprovado&plano={plano_id}&valor={valor:.2f}",
            "failure": f"{base_url}/?pagamento=falha&plano={plano_id}",
            "pending": f"{base_url}/?pagamento=pendente&plano={plano_id}",
        },
        "auto_return": "approved",
        "external_reference": f"{email_usuario}|{plano_id}",
    }

    req = urllib.request.Request(
        url="https://api.mercadopago.com/checkout/preferences",
        data=json.dumps(preference_data).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json",
            "Accept": "application/json",
            "User-Agent": "InteligenciaPrevidenciaria/1.0",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            return dados["init_point"]
    except urllib.error.HTTPError as e:
        detalhe = e.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"HTTP {e.code}: {detalhe}")


def obter_url_checkout_plano(plano_id: str, email_usuario: str | None, link_fallback: str) -> str:
    if not email_usuario:
        return link_fallback
    try:
        return criar_preferencia_checkout(plano_id, email_usuario)
    except Exception as e:
        st.toast(f"Falha preferência {plano_id}: {e}")
        return link_fallback


def _get_supabase_admin() -> Client:
    url = ""
    try:
        url, _ = _obter_credenciais_supabase()
    except Exception:
        url = ""

    if not url:
        url = "https://lcvwzgbyztzxrambotaw.supabase.co"

    service_key = ""
    try:
        if "supabase" in st.secrets:
            sec_sb = st.secrets["supabase"]
            for chave_sb in ("service_key_role", "service_role_key"):
                if chave_sb in sec_sb and str(sec_sb[chave_sb]).strip():
                    service_key = str(sec_sb[chave_sb]).strip()
                    break
        if not service_key:
            for chave_raiz in ("SERVICE_ROLE_KEY", "SUPABASE_SERVICE_ROLE_KEY", "SERVICE_KEY_ROLE"):
                if chave_raiz in st.secrets and str(st.secrets[chave_raiz]).strip():
                    service_key = str(st.secrets[chave_raiz]).strip()
                    break
    except Exception:
        service_key = ""

    if service_key:
        return create_client(url, service_key)
    return get_supabase()


def _tentar_resgatar_cupom_unico_supabase(codigo: str, email_usuario: str | None) -> tuple[bool, str]:
    if not email_usuario:
        return False, "Crie sua conta gratuita ou faça login antes de ativar um cupom."
    try:
        client = _get_supabase_admin()
        resp = client.rpc(
            "resgatar_cupom_dossie",
            {
                "p_codigo": codigo.strip().upper(),
                "p_usuario": email_usuario.strip().lower(),
            },
        ).execute()
        resultado = resp.data[0] if resp.data else None
        if resultado and resultado.get("ok"):
            return True, resultado.get("mensagem", "Cupom resgatado com sucesso!")
        return False, (resultado.get("mensagem") if resultado else "Cupom inválido, já utilizado ou expirado.")
    except Exception as e:
        return False, f"Erro ao validar cupom: {e}"


_secrets_acesso = st.secrets.get("codigos_acesso", {})
CODIGOS_DOSSIE_AVULSO = {c.strip().upper() for c in _secrets_acesso.get("dossie_avulso", [])}
CODIGOS_PASSE_ILIMITADO = {c.strip().upper() for c in _secrets_acesso.get("passe_ilimitado", [])}
CODIGOS_DESCONTO_50 = {c.strip().upper() for c in _secrets_acesso.get("desconto_50", [])}
CODIGOS_BRINDE_GRATIS = {c.strip().upper() for c in _secrets_acesso.get("brinde_gratis", [])}
TODOS_CODIGOS_PAGOS = CODIGOS_DOSSIE_AVULSO | CODIGOS_PASSE_ILIMITADO

acesso_url = st.query_params.get("acesso", "").strip().upper()
pagina_url = st.query_params.get("pagina", "").strip().lower()
status_pgto = st.query_params.get("pagamento", "").strip().lower()
status_mp = st.query_params.get("status", "").strip().lower()
plano_url = st.query_params.get("plano", "").strip().upper()
payment_id_url = (st.query_params.get("payment_id") or st.query_params.get("collection_id") or "").strip()

retorno_mp_aprovado = (status_pgto == "aprovado") or (status_mp == "approved")
is_conversao_paga = (pagina_url == "obrigado") or (acesso_url in TODOS_CODIGOS_PAGOS) or retorno_mp_aprovado

valor_conversao = 0.0
if is_conversao_paga:
    valor_padrao_plano = PLANOS.get(plano_url, {}).get("valor", 19.90)
    try:
        valor_conversao = float(st.query_params.get("valor", valor_padrao_plano))
    except (ValueError, TypeError):
        valor_conversao = valor_padrao_plano

chave_conv_sessao = f"conv_gads_disparada_{payment_id_url or plano_url or pagina_url or acesso_url}"
script_evento_compra = ""
if is_conversao_paga and not st.session_state.get(chave_conv_sessao):
    st.session_state[chave_conv_sessao] = True
    script_evento_compra = f"""
      window.parent.gtag('event', 'conversion', {{
          'send_to': 'AW-18585331316/Fwq0CLj10L0dEPTMlp5F',
          'value': {valor_conversao:.2f},
          'currency': 'BRL',
          'transaction_id': '{payment_id_url}'
      }});
    """

components.html(f"""
<script>
  try {{
    var parentDoc = window.parent.document;

    if (parentDoc.documentElement) {{
      parentDoc.documentElement.setAttribute('lang', 'pt-BR');
    }}

    var canonHref = "{URL_DOMINIO_PRINCIPAL}";
    var canonEl = parentDoc.querySelector('link[rel="canonical"]');
    if (!canonEl) {{
      canonEl = parentDoc.createElement('link');
      canonEl.setAttribute('rel', 'canonical');
      parentDoc.head.appendChild(canonEl);
    }}
    canonEl.setAttribute('href', canonHref);

    var ogUrlEl = parentDoc.querySelector('meta[property="og:url"]');
    if (!ogUrlEl) {{
      ogUrlEl = parentDoc.createElement('meta');
      ogUrlEl.setAttribute('property', 'og:url');
      parentDoc.head.appendChild(ogUrlEl);
    }}
    ogUrlEl.setAttribute('content', canonHref);

    var ogSiteEl = parentDoc.querySelector('meta[property="og:site_name"]');
    if (!ogSiteEl) {{
      ogSiteEl = parentDoc.createElement('meta');
      ogSiteEl.setAttribute('property', 'og:site_name');
      parentDoc.head.appendChild(ogSiteEl);
    }}
    ogSiteEl.setAttribute('content', 'Inteligência Previdenciária & Auditoria');

    var descText = "Auditoria automatizada do CNIS, análise de vínculos e indicadores do INSS (PREC-MENOR-MIN, IEAN, PEXT), aposentadoria especial, regra PCD (LC 142/2013) e cálculo de RMI desde 1994.";
    var descEl = parentDoc.querySelector('meta[name="description"]');
    if (!descEl) {{
      descEl = parentDoc.createElement('meta');
      descEl.setAttribute('name', 'description');
      parentDoc.head.appendChild(descEl);
    }}
    descEl.setAttribute('content', descText);

    var ogDescEl = parentDoc.querySelector('meta[property="og:description"]');
    if (!ogDescEl) {{
      ogDescEl = parentDoc.createElement('meta');
      ogDescEl.setAttribute('property', 'og:description');
      parentDoc.head.appendChild(ogDescEl);
    }}
    ogDescEl.setAttribute('content', descText);

    var kwText = "auditoria CNIS, análise CNIS, extrato CNIS INSS, cálculo aposentadoria, planejamento previdenciário, aposentadoria PCD LC 142/2013, aposentadoria especial, PREC-MENOR-MIN, IEAN, PEXT, cálculo RMI";
    var kwEl = parentDoc.querySelector('meta[name="keywords"]');
    if (!kwEl) {{
      kwEl = parentDoc.createElement('meta');
      kwEl.setAttribute('name', 'keywords');
      parentDoc.head.appendChild(kwEl);
    }}
    kwEl.setAttribute('content', kwText);

    if (!parentDoc.getElementById('ld-json-seo-previdenciario')) {{
      var ld = parentDoc.createElement('script');
      ld.id = 'ld-json-seo-previdenciario';
      ld.type = 'application/ld+json';
      ld.textContent = JSON.stringify({{
        "@context": "https://schema.org",
        "@type": "WebApplication",
        "name": "Inteligência Previdenciária & Auditoria",
        "url": canonHref,
        "inLanguage": "pt-BR",
        "applicationCategory": "FinanceApplication",
        "operatingSystem": "Web",
        "description": descText
      }});
      parentDoc.head.appendChild(ld);
    }}

    if (!parentDoc.getElementById('gtm-script-5296H925')) {{
      var s = parentDoc.createElement('script');
      s.id = 'gtm-script-5296H925';
      s.async = true;
      s.src = 'https://googletagmanager.com/gtm.js?id=GTM-5296H925';
      parentDoc.head.appendChild(s);
      window.parent.dataLayer = window.parent.dataLayer || [];
      window.parent.gtag = function(){{window.parent.dataLayer.push(arguments);}};
      window.parent.gtag('js', new Date());
      window.parent.gtag('config', 'AW-18585331316');
    }}
    if (window.parent.gtag) {{
      {script_evento_compra}
    }}
  }} catch (e) {{
    console.log(e);
  }}
</script>
""", height=0, width=0)

if retorno_mp_aprovado:
    nome_plano_retornado = PLANOS.get(plano_url, {}).get("titulo", plano_url or "Dossiê Completo")
    st.query_params.clear()
    if plano_url == "PASSE_7D" or abs(valor_conversao - 39.90) < 0.05:
        detalhe_retorno = "Seu **Passe de 7 Dias** está ativo! Envie o PDF do CNIS abaixo para gerar e baixar quantos dossiês quiser durante os próximos **7 dias**."
    elif plano_url == "PASSE_30D" or abs(valor_conversao - 69.90) < 0.05:
        detalhe_retorno = "Seu **Passe de 30 Dias** está ativo! Envie o PDF do CNIS abaixo para gerar e baixar quantos dossiês quiser durante os próximos **30 dias**."
    else:
        detalhe_retorno = "Seu **Dossiê Avulso** está liberado! Envie o PDF do CNIS abaixo para destravar os **6 serviços completos** e baixar o **PDF + Excel** agora mesmo."
    st.success(f"✅ Pagamento aprovado ({nome_plano_retornado} — R$ {valor_conversao:.2f})! {detalhe_retorno} Se o status na Área do Assinante ainda não mudou, clique em '🔄 Atualizar'.")
elif status_pgto == "pendente" or status_mp == "pending":
    st.query_params.clear()
    st.info("⏳ Seu pagamento está em processamento no Mercado Pago. A confirmação automática pode levar até 1 hora (geralmente ocorre em poucos minutos) — clique em '🔄 Atualizar' na Área do Assinante para conferir.")
elif status_pgto == "falha" or status_mp == "rejected":
    st.query_params.clear()
    st.warning("⚠️ O pagamento não foi concluído. Você pode tentar novamente quando quiser.")

if pagina_url == "obrigado":
    cod_vip = acesso_url
    plano_txt = "Passe Ilimitado VIP" if cod_vip in CODIGOS_PASSE_ILIMITADO else "Dossiê Completo Avulso"
    st.markdown(f"""
    <div style="max-width:620px; margin:2.5rem auto; background:linear-gradient(135deg,#0F293A 0%,#1B3B52 100%); border:2px solid #C59B27; border-radius:14px; padding:2.2rem 2rem; text-align:center; color:#FFFFFF; box-shadow:0 10px 25px rgba(15,41,58,0.25);">
        <div style="display:inline-block; background:#25D366; color:#0F293A; font-weight:800; font-size:0.78rem; padding:4px 14px; border-radius:20px; text-transform:uppercase; margin-bottom:1rem;">✅ Pagamento Confirmado com Sucesso</div>
        <div style="font-size:1.75rem; font-weight:800; color:#F3D06B; margin-bottom:0.6rem;">Obrigado por escolher a Inteligência Previdenciária!</div>
        <p style="font-size:1rem; color:#E2E8F0; line-height:1.55; margin-bottom:1.4rem;">
            Seu acesso ao <strong>{plano_txt}</strong> já está liberado.<br>
            Clique no botão dourado abaixo para acessar o sistema com todos os cálculos e downloads desbloqueados.
        </p>
        <a href="/" target="_self" style="display:inline-block; background:#C59B27; color:#0F293A !important; font-weight:800; font-size:1.05rem; padding:0.85rem 2rem; border-radius:8px; text-decoration:none !important;">
            🚀 Acessar Meu Dossiê Completo Agora
        </a>
    </div>
    """, unsafe_allow_html=True)
    st.stop()

_links_secrets = st.secrets.get("links_pagamento", {})
LINK_MP_AVULSO_19 = _links_secrets.get("avulso", "https://mpago.la/1XEo7nL")
LINK_MP_DESCONTO_50 = LINK_MP_AVULSO_19
LINK_MP_PASSE_7D = _links_secrets.get("passe_7d", "https://mpago.la/2aGyJn9")
LINK_MP_PASSE_30D = _links_secrets.get("passe_30d", "https://mpago.la/2iXqtct")
EMAIL_SUPORTE = "inteligenciaprevidenciariaaudi@gmail.com"
WHATSAPP_NUMERO = "5521968807955"

if "plano_ativo" not in st.session_state:
    st.session_state["plano_ativo"] = "GRATUITO"
if "desconto_50" not in st.session_state:
    st.session_state["desconto_50"] = False
if "abrir_acesso_mobile" not in st.session_state:
    st.session_state["abrir_acesso_mobile"] = False
if "gaveta_ia_aberta" not in st.session_state:
    st.session_state["gaveta_ia_aberta"] = False
if "revelar_preco_dossie" not in st.session_state:
    st.session_state["revelar_preco_dossie"] = False
if "mensagens_ia" not in st.session_state:
    st.session_state["mensagens_ia"] = [
        {
            "role": "assistant",
            "content": "✦ **Gemini** aqui! Posso conversar sobre dúvidas de **CNIS**, pendências no INSS, tempo concomitante, aposentadoria especial ou regra PCD (LC 142/2013). *(O cálculo oficial do seu extrato continua no motor da página.)*"
        }
    ]

if acesso_url in CODIGOS_PASSE_ILIMITADO:
    st.session_state["plano_ativo"] = "ILIMITADO"
elif acesso_url in CODIGOS_DOSSIE_AVULSO:
    st.session_state["plano_ativo"] = "DOSSIE"
elif acesso_url in CODIGOS_BRINDE_GRATIS:
    st.session_state["plano_ativo"] = "BRINDE"
elif acesso_url in CODIGOS_DESCONTO_50:
    st.session_state["desconto_50"] = True

if st.query_params.get("abrir_conta") == "1":
    st.query_params.pop("abrir_conta", None)
    st.session_state["abrir_acesso_mobile"] = True

st.markdown("""
<style>
    @media (min-width: 769px) {
        .st-key-menu_celular,
        .mobile-only-block,
        .mobile-video-card {
            display: none !important;
        }
    }
    @media (max-width: 768px) {
        .desktop-only-block,
        .tv-video-card {
            display: none !important;
        }
        [data-testid="stFileUploader"] section {
            display: flex !important;
            flex-direction: column !important;
            align-items: center !important;
            justify-content: center !important;
            text-align: center !important;
            padding: 1rem 0.9rem !important;
        }
        [data-testid="stFileUploader"] section > div {
            display: flex !important;
            flex-direction: column !important;
            align-items: center !important;
            justify-content: center !important;
            text-align: center !important;
            width: 100% !important;
            margin: 0 auto !important;
        }
        [data-testid="stFileUploader"] button {
            width: 100% !important;
            max-width: 260px !important;
            margin: 0 auto 0.35rem auto !important;
            display: block !important;
        }
        [data-testid="stFileUploader"] small {
            text-align: center !important;
            margin: 0 auto !important;
        }
        .mobile-video-card {
            background: linear-gradient(180deg, #0F293A 0%, #16364D 100%);
            border: 2px solid #C59B27;
            border-radius: 12px;
            padding: 0.75rem 0.8rem;
            margin: 0.45rem 0 0.85rem 0;
            box-shadow: 0 6px 16px rgba(15, 41, 58, 0.18);
        }
        .mobile-video-title {
            color: #F3D06B;
            font-size: 0.88rem;
            font-weight: 800;
            text-align: center;
            margin-bottom: 0.2rem;
        }
        .mobile-video-sub {
            color: #E2E8F0;
            font-size: 0.76rem;
            text-align: center;
            margin-bottom: 0.55rem;
            line-height: 1.3;
        }
        .mobile-video-wrapper {
            position: relative;
            width: 100%;
            max-width: 310px;
            aspect-ratio: 9 / 16;
            margin: 0 auto;
            border-radius: 10px;
            overflow: hidden;
            background-color: #000000;
            border: 1.5px solid rgba(197, 155, 39, 0.5);
        }
        .mobile-video-wrapper iframe {
            position: absolute;
            inset: 0;
            width: 100%;
            height: 100%;
            border: 0;
        }
    }

    section[data-testid="stSidebar"] .tv-video-card {
        background-color: #0F293A;
        border: 1.5px solid #C59B27;
        border-radius: 10px;
        padding: 7px 8px;
        margin-top: 0.45rem;
        margin-bottom: 0.45rem;
        box-shadow: 0 3px 10px rgba(0, 0, 0, 0.25);
    }
    section[data-testid="stSidebar"] .tv-video-title {
        color: #F3D06B;
        font-size: 0.78rem;
        font-weight: 800;
        margin-bottom: 5px;
        text-align: center;
        letter-spacing: 0.2px;
    }
    section[data-testid="stSidebar"] .tv-video-wrapper {
        position: relative;
        width: 100%;
        aspect-ratio: 16 / 9;
        border-radius: 6px;
        overflow: hidden;
        background-color: #000000;
        border: 1px solid rgba(197, 155, 39, 0.35);
    }
    section[data-testid="stSidebar"] .tv-video-wrapper iframe {
        position: absolute;
        inset: 0;
        width: 100%;
        height: 100%;
        border: 0;
    }
    section[data-testid="stSidebar"] .tv-video-caption {
        color: #E2E8F0;
        font-size: 0.7rem;
        line-height: 1.25;
        margin-top: 4px;
        text-align: center;
    }

    #MainMenu,
    footer,
    header,
    [data-testid="stToolbar"],
    [data-testid="stToolbarActions"],
    [data-testid="stDecoration"],
    [data-testid="stStatusWidget"],
    [data-testid="stAppDeployButton"],
    [data-testid="stBottom"],
    [data-testid="stBottomBlockContainer"],
    [class^="viewerBadge_"],
    [class*="viewerBadge"],
    [class*="stActionButton"],
    div[class*="StatusWidget"] {
        display: none !important;
        visibility: hidden !important;
        height: 0 !important;
        max-height: 0 !important;
        min-height: 0 !important;
        margin: 0 !important;
        padding: 0 !important;
        overflow: hidden !important;
        pointer-events: none !important;
    }

    div[data-testid="stColumn"]:nth-of-type(3) a[data-testid="stBaseLinkButton-secondary"] {
        background-color: #25D366 !important;
        color: #FFFFFF !important;
        border: 1px solid #1EBE5D !important;
        font-weight: 700 !important;
    }
    div[data-testid="stColumn"]:nth-of-type(3) a[data-testid="stBaseLinkButton-secondary"]:hover {
        background-color: #1EBE5D !important;
    }

    html,
    body,
    .stApp,
    [data-testid="stAppViewContainer"],
    [data-testid="stMain"],
    [data-testid="stMainBlockContainer"] {
        min-height: 0 !important;
        height: auto !important;
    }

    .block-container {
        padding-top: 1.1rem !important;
        padding-bottom: 0.5rem !important;
        min-height: 0 !important;
        max-width: 1180px !important;
        margin: 0 auto !important;
    }

    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0F293A 0%, #16364D 100%) !important;
        border-right: 2px solid #C59B27 !important;
        height: auto !important;
        min-height: 0 !important;
    }

    @media (min-width: 769px) {
        section[data-testid="stSidebar"] {
            width: 315px !important;
            min-width: 315px !important;
            max-width: 315px !important;
            transform: none !important;
            visibility: visible !important;
        }
        section[data-testid="stSidebar"] > div {
            width: 315px !important;
            padding-top: 1.2rem !important;
            padding-bottom: 0.5rem !important;
            height: auto !important;
            min-height: 0 !important;
        }
        [data-testid="stSidebarCollapseButton"],
        [data-testid="collapsedControl"] {
            display: none !important;
        }
    }

    @media (max-width: 768px) {
        section[data-testid="stSidebar"],
        [data-testid="stSidebarCollapseButton"],
        [data-testid="collapsedControl"] {
            display: none !important;
        }
        .block-container {
            padding-top: 0.5rem !important;
            padding-left: 0.7rem !important;
            padding-right: 0.7rem !important;
            padding-bottom: 4.5rem !important;
            max-width: 100% !important;
        }
    }

    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3,
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
    [data-testid="stSidebar"] [data-testid="stRadio"] label,
    [data-testid="stSidebar"] [data-testid="stRadio"] p,
    [data-testid="stSidebar"] [data-testid="stRadio"] span,
    [data-testid="stSidebar"] [data-testid="stCheckbox"] label,
    [data-testid="stSidebar"] [data-testid="stCheckbox"] p,
    [data-testid="stSidebar"] [data-testid="stCheckbox"] span {
        color: #FFFFFF !important;
        font-weight: 500 !important;
    }

    [data-testid="stSidebar"] [data-testid="stCaptionContainer"] p,
    [data-testid="stSidebar"] small {
        color: #E2E8F0 !important;
        opacity: 1 !important;
    }

    [data-testid="stSidebar"] button[kind="primary"] {
        background-color: #0F293A !important;
        border: 1.5px solid #C59B27 !important;
        color: #FFFFFF !important;
    }

    [data-testid="stSidebar"] [data-testid="stExpander"] summary,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary p,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary span,
    [data-testid="stSidebar"] [data-testid="stExpander"] [data-testid="stWidgetLabel"] p,
    [data-testid="stSidebar"] [data-testid="stExpander"] [data-testid="stCaptionContainer"] p,
    [data-testid="stSidebar"] [data-testid="stExpander"] label,
    [data-testid="stSidebar"] [data-testid="stExpander"] p {
        color: #0F293A !important;
    }

    .sidebar-card {
        background: linear-gradient(180deg, #FFFDF5 0%, #FFFFFF 100%);
        padding: 0.75rem 0.9rem;
        border-radius: 10px;
        border: 1.5px solid rgba(197, 155, 39, 0.55);
        border-left: 5px solid #C59B27;
        margin-bottom: 0.75rem;
        box-shadow: 0 3px 10px rgba(197, 155, 39, 0.12);
    }
    .sidebar-title {
        font-size: 0.85rem;
        font-weight: 800;
        color: #0F293A !important;
        margin-bottom: 0.2rem;
        text-transform: uppercase;
        letter-spacing: 0.4px;
    }
    .security-badge {
        background: linear-gradient(180deg, #FFFDF5 0%, #FFFFFF 100%);
        border: 1.5px solid rgba(197, 155, 39, 0.55);
        border-left: 5px solid #C59B27;
        color: #0F293A !important;
        padding: 0.75rem 0.85rem;
        border-radius: 10px;
        font-size: 0.8rem;
        line-height: 1.35;
        margin-top: 0.75rem;
    }
    .hero-box {
        background: linear-gradient(135deg, #0F293A 0%, #1B3B52 100%);
        padding: 1.15rem 1.8rem;
        border-radius: 10px;
        border-bottom: 3px solid #C59B27;
        color: #FFFFFF;
        margin-bottom: 0.7rem;
        box-shadow: 0 6px 18px -5px rgba(15, 41, 58, 0.15);
        display: flex;
        align-items: flex-start;
        justify-content: flex-start;
        gap: 1rem;
    }
    .hero-badge {
        display: inline-block;
        background-color: rgba(197, 155, 39, 0.2);
        color: #F3D06B;
        padding: 2px 10px;
        border-radius: 20px;
        font-size: 0.72rem;
        font-weight: 600;
        letter-spacing: 0.7px;
        text-transform: uppercase;
        margin-bottom: 0.35rem;
        border: 1px solid rgba(197, 155, 39, 0.4);
    }
    .hero-title {
        font-size: 1.4rem;
        font-weight: 700;
        margin: 0 0 0.25rem 0;
        letter-spacing: -0.4px;
        line-height: 1.25;
        text-transform: none;
        overflow-wrap: break-word;
        word-break: normal;
    }
    .hero-subtitle {
        font-size: 0.88rem;
        color: #CBD5E1;
        margin: 0;
        line-height: 1.42;
        overflow-wrap: break-word;
        word-break: normal;
    }
    .intro-didatica-grid {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 0.65rem;
        margin: 0 0 0.85rem 0;
    }
    .intro-didatica-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #C59B27;
        border-radius: 9px;
        padding: 0.65rem 0.85rem;
        box-shadow: 0 2px 6px rgba(15, 41, 58, 0.04);
    }
    .intro-didatica-title {
        font-size: 0.84rem;
        font-weight: 800;
        color: #0F293A;
        margin-bottom: 0.2rem;
    }
    .intro-didatica-text {
        font-size: 0.78rem;
        color: #475569;
        line-height: 1.38;
        margin: 0;
    }
    [data-testid="stExpander"] {
        background: linear-gradient(90deg, #FFFDF5 0%, #FFFFFF 100%);
        border: 1.5px solid #C59B27;
        border-left: 5px solid #C59B27;
        border-radius: 10px;
        margin-bottom: 0.65rem;
    }
    [data-testid="stExpander"] summary {
        font-weight: 700 !important;
        color: #0F293A !important;
        font-size: 0.94rem !important;
        padding: 0.55rem 0.9rem !important;
    }
    [data-testid="stFileUploader"] section {
        background: linear-gradient(180deg, #FFFDF5 0%, #FFF8E1 100%);
        border: 4px dashed #C59B27 !important;
        border-radius: 14px;
        padding: 1.15rem 1.35rem;
        box-shadow: 0 6px 18px rgba(197, 155, 39, 0.24);
        overflow: hidden;
    }
    [data-testid="stFileUploader"] button {
        background-color: #C59B27 !important;
        color: #0F293A !important;
        border: 3px solid #0F293A !important;
        font-weight: 800 !important;
        font-size: 1rem !important;
        padding: 0.65rem 1.5rem !important;
        border-radius: 10px !important;
        box-shadow: 0 4px 10px rgba(15, 41, 58, 0.22);
    }
    [data-testid="stFileUploader"] button:hover {
        background-color: #D4AA32 !important;
        border: 3px solid #0F293A !important;
        transform: translateY(-1px);
    }
    [data-testid="stFileUploader"] small {
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
        max-width: 100%;
        display: block;
    }
    .pricing-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
        gap: 0.9rem;
        margin: 0.5rem 0 1rem 0;
    }
    .plan-card {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 0.95rem 1.1rem;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        box-shadow: 0 3px 8px rgba(15, 41, 58, 0.04);
    }
    .plan-card.featured {
        background: linear-gradient(180deg, #0F293A 0%, #16364D 100%);
        border: 2px solid #C59B27;
        color: #FFFFFF;
    }
    .plan-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 0.2rem;
    }
    .plan-badge {
        background-color: #C59B27;
        color: #0F293A;
        font-size: 0.68rem;
        font-weight: 800;
        padding: 2px 8px;
        border-radius: 10px;
        text-transform: uppercase;
    }
    .plan-name {
        font-size: 1rem;
        font-weight: 700;
    }
    .plan-price {
        font-size: 1.4rem;
        font-weight: 800;
        margin: 0.15rem 0 0.4rem 0;
    }
    .plan-price span {
        font-size: 0.78rem;
        font-weight: 400;
        opacity: 0.85;
    }
    .plan-list {
        list-style: none;
        padding: 0;
        margin: 0 0 0.7rem 0;
        font-size: 0.82rem;
        line-height: 1.5;
    }
    .plan-cta {
        display: block;
        text-align: center;
        padding: 0.55rem 0.8rem;
        border-radius: 8px;
        font-weight: 700;
        text-decoration: none !important;
        font-size: 0.86rem;
        margin-top: 0.4rem;
    }
    .cta-outline {
        border: 1.5px solid #0F293A;
        color: #0F293A !important;
        background-color: #F8FAFC;
    }
    .cta-gold {
        background-color: #C59B27;
        color: #0F293A !important;
    }
    .cta-gold-outline {
        border: 1.5px solid #C59B27;
        color: #F3D06B !important;
        background-color: rgba(197, 155, 39, 0.12);
    }
    .dossie-pill-hint {
        display: inline-block;
        font-size: 0.74rem;
        font-weight: 700;
        color: #8A6810;
        background: #FFFDF5;
        border: 1px solid #C59B27;
        border-radius: 20px;
        padding: 2px 9px;
        margin-bottom: 0.45rem;
    }
    .plan-card.featured .dossie-pill-hint {
        color: #F3D06B;
        background: rgba(197, 155, 39, 0.16);
        border-color: rgba(197, 155, 39, 0.55);
    }
    .feature-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
        gap: 0.7rem;
        margin-top: 0.4rem;
        margin-bottom: 1.2rem;
    }
    .feature-card {
        background: linear-gradient(180deg, #FFFFFF 0%, #FFFDF5 100%);
        border: 1px solid #E2E8F0;
        border-top: 3px solid #C59B27;
        border-radius: 8px;
        padding: 0.75rem 0.85rem;
        box-shadow: 0 2px 6px rgba(15, 41, 58, 0.04);
    }
    .feature-title {
        font-size: 0.85rem;
        font-weight: 700;
        color: #0F293A;
        margin-bottom: 0.25rem;
    }
    .feature-desc {
        font-size: 0.78rem;
        color: #475569;
        line-height: 1.38;
        margin: 0;
    }
    .metric-card {
        background-color: #FFFFFF;
        padding: 1.15rem;
        border-radius: 10px;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #0F293A;
        margin-bottom: 0.5rem;
    }
    .metric-card.highlight {
        border-left: 5px solid #C59B27;
        background: linear-gradient(to right, #FFFFFF, #FFFDF5);
    }
    .metric-label {
        font-size: 0.8rem;
        color: #64748B;
        text-transform: uppercase;
        font-weight: 600;
        margin-bottom: 0.3rem;
    }
    .metric-value {
        font-size: 1.45rem;
        font-weight: 700;
        color: #0F293A;
    }
    .metric-sub {
        font-size: 0.8rem;
        color: #059669;
        font-weight: 500;
        margin-top: 0.2rem;
    }
    .metric-card.danger {
        border-left: 5px solid #DC2626;
        background: linear-gradient(to right, #FEF2F2, #FFFFFF);
        border-color: #FECACA;
    }
    .metric-card.danger .metric-label {
        color: #991B1B;
    }
    .metric-card.danger .metric-value {
        color: #DC2626;
    }
    .metric-card.danger .metric-sub {
        color: #B91C1C;
        font-weight: 700;
    }
    .apos-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
        gap: 0.85rem;
        margin: 0.65rem 0 1rem 0;
    }
    .apos-card {
        background: #FDF5F5;
        border: 1px solid #F5D0D0;
        border-left: 5px solid #B92D2D;
        border-radius: 10px;
        padding: 0.9rem 1rem;
        box-shadow: 0 3px 10px rgba(185, 45, 45, 0.06);
    }
    .apos-title {
        font-size: 0.94rem;
        font-weight: 800;
        color: #B92D2D;
        margin-bottom: 0.35rem;
    }
    .apos-meta {
        font-size: 0.82rem;
        color: #0F293A;
        margin-bottom: 0.22rem;
    }
    .apos-pend-title {
        font-size: 0.75rem;
        font-weight: 800;
        color: #B92D2D;
        text-transform: uppercase;
        margin-top: 0.45rem;
        margin-bottom: 0.2rem;
    }
    .apos-pend-item {
        font-size: 0.79rem;
        color: #334155;
        font-weight: 600;
        margin-bottom: 0.16rem;
        line-height: 1.35;
    }
    .alert-red-box {
        background: linear-gradient(135deg, #7F1D1D 0%, #991B1B 100%);
        border: 2px solid #F87171;
        border-left: 6px solid #EF4444;
        border-radius: 12px;
        padding: 1.15rem 1.35rem;
        color: #FFFFFF;
        margin: 0.95rem 0 1rem 0;
        box-shadow: 0 8px 22px rgba(185, 28, 28, 0.28);
    }
    .alert-red-badge {
        display: inline-block;
        background-color: #FEE2E2;
        color: #991B1B;
        font-size: 0.72rem;
        font-weight: 800;
        letter-spacing: 0.5px;
        text-transform: uppercase;
        padding: 3px 10px;
        border-radius: 20px;
        margin-bottom: 0.45rem;
    }
    .alert-red-title {
        font-size: 1.08rem;
        font-weight: 800;
        color: #FFFFFF;
        margin: 0 0 0.4rem 0;
        line-height: 1.35;
    }
    .alert-red-text {
        font-size: 0.88rem;
        color: #FEE2E2;
        margin: 0 0 0.75rem 0;
        line-height: 1.5;
    }
    .alert-red-cta {
        display: inline-block;
        background-color: #FEF2F2;
        color: #991B1B !important;
        border: 1.5px solid #FCA5A5;
        font-weight: 800;
        font-size: 0.88rem;
        padding: 0.65rem 1.25rem;
        border-radius: 8px;
        text-decoration: none !important;
        text-align: center;
    }
    .alert-red-cta:hover {
        background-color: #FFFFFF;
    }
    .save-warning-box {
        background: linear-gradient(135deg, #0F293A 0%, #16364D 100%);
        border: 2px solid #C59B27;
        border-left: 6px solid #F3D06B;
        border-radius: 12px;
        padding: 1.05rem 1.25rem;
        color: #FFFFFF;
        font-size: 0.88rem;
        line-height: 1.5;
        margin: 1rem 0 0.85rem 0;
        box-shadow: 0 6px 18px rgba(15, 41, 58, 0.16);
    }
    .save-warning-badge {
        display: inline-block;
        background: #C59B27;
        color: #0F293A;
        font-size: 0.7rem;
        font-weight: 800;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        padding: 2px 9px;
        border-radius: 20px;
        margin-bottom: 0.45rem;
    }
    .save-warning-title {
        font-size: 1rem;
        font-weight: 800;
        color: #F3D06B;
        margin-bottom: 0.35rem;
    }
    .save-warning-support {
        margin-top: 0.65rem;
        padding-top: 0.6rem;
        border-top: 1px solid rgba(197, 155, 39, 0.35);
        font-size: 0.83rem;
        color: #F8FAFC;
    }
    .stButton > button[kind="primary"] {
        background-color: #0F293A;
        border: 2px solid #C59B27;
        color: #FFFFFF;
        font-weight: 700;
        padding: 0.65rem 1.5rem;
        border-radius: 8px;
        font-size: 0.98rem;
    }
    .lgpd-upload-header {
        display: flex;
        align-items: center;
        flex-wrap: wrap;
        gap: 8px;
        margin: 0.25rem 0 0.45rem 0;
    }
    .lgpd-upload-title {
        font-size: 1.12rem;
        font-weight: 700;
        color: #0F293A;
        margin: 0;
    }
    .lgpd-pill-trigger {
        display: inline-flex;
        align-items: center;
        gap: 5px;
        background: #FFFDF5;
        border: 1.5px solid #C59B27;
        color: #0F293A;
        font-size: 0.76rem;
        font-weight: 700;
        padding: 3px 10px;
        border-radius: 20px;
    }

    .floating-container {
        position: fixed;
        bottom: 20px;
        right: 18px;
        display: flex;
        flex-direction: column;
        align-items: flex-end;
        gap: 8px;
        z-index: 9999;
    }
    .float-btn {
        display: flex;
        align-items: center;
        gap: 7px;
        padding: 9px 14px;
        border-radius: 50px;
        font-size: 0.83rem;
        font-weight: 700;
        text-decoration: none !important;
        box-shadow: 0 6px 16px rgba(15, 41, 58, 0.25);
        transition: transform 0.15s ease;
    }
    .float-btn:hover {
        transform: translateY(-2px);
    }
    .float-gemini {
        background: linear-gradient(135deg, #0F293A 0%, #1B3B52 100%);
        color: #F3D06B !important;
        border: 1.5px solid #C59B27;
    }
    .float-support {
        background-color: #25D366;
        color: #FFFFFF !important;
        border: 1.5px solid #1EBE5D;
    }

    .st-key-caixa_lateral_inss {
        position: fixed !important;
        top: 24px !important;
        right: 22px !important;
        width: 370px !important;
        max-width: calc(100vw - 24px) !important;
        max-height: calc(100vh - 48px) !important;
        overflow-y: auto !important;
        background: linear-gradient(180deg, #0F293A 0%, #15344A 100%) !important;
        border: 2px solid #C59B27 !important;
        border-radius: 14px !important;
        padding: 0.95rem 1rem !important;
        z-index: 10002 !important;
        box-shadow: 0 14px 34px rgba(15, 41, 58, 0.35) !important;
        color: #FFFFFF !important;
    }
    .st-key-caixa_lateral_inss [data-testid="stWidgetLabel"] p,
    .st-key-caixa_lateral_inss [data-testid="stCaptionContainer"] p,
    .st-key-caixa_lateral_inss p,
    .st-key-caixa_lateral_inss label {
        color: #F8FAFC !important;
    }
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] {
        background: rgba(255, 255, 255, 0.06) !important;
        border: 1px solid rgba(197, 155, 39, 0.28) !important;
        border-radius: 10px !important;
        padding: 0.5rem 0.65rem !important;
        margin-bottom: 0.45rem !important;
    }
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"],
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] p,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] li,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] span,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] strong,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] em,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] div,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] ul,
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] ol {
        font-size: 0.84rem !important;
        line-height: 1.45 !important;
        color: #FFFFFF !important;
        opacity: 1 !important;
    }
    .st-key-caixa_lateral_inss [data-testid="stChatMessage"] li::marker {
        color: #F3D06B !important;
    }
    .st-key-caixa_lateral_inss button[kind="secondary"],
    .st-key-caixa_lateral_inss [data-testid="stBaseButton-secondary"] {
        background: #F8E7B2 !important;
        color: #0F293A !important;
        border: 1.5px solid #C59B27 !important;
        font-weight: 800 !important;
        border-radius: 8px !important;
    }
    .st-key-caixa_lateral_inss button[kind="secondary"] p,
    .st-key-caixa_lateral_inss button[kind="secondary"] span,
    .st-key-caixa_lateral_inss button[kind="secondary"] div,
    .st-key-caixa_lateral_inss [data-testid="stBaseButton-secondary"] p,
    .st-key-caixa_lateral_inss [data-testid="stBaseButton-secondary"] span,
    .st-key-caixa_lateral_inss [data-testid="stBaseButton-secondary"] div {
        color: #0F293A !important;
        font-weight: 800 !important;
        opacity: 1 !important;
    }
    .st-key-caixa_lateral_inss button[kind="secondary"]:hover,
    .st-key-caixa_lateral_inss [data-testid="stBaseButton-secondary"]:hover {
        background: #C59B27 !important;
        color: #0F293A !important;
    }
    .st-key-caixa_lateral_inss input {
        color: #0F293A !important;
        background-color: #FFFFFF !important;
        font-weight: 600 !important;
    }

    @media (max-width: 768px) {
        .hero-box {
            flex-direction: row;
            align-items: center;
            text-align: left !important;
            padding: 0.75rem 0.85rem !important;
            gap: 0.65rem !important;
            margin-bottom: 0.55rem !important;
        }
        .hero-box > div {
            text-align: left !important;
            width: 100%;
        }
        .hero-logo {
            width: 48px !important;
            height: 48px !important;
        }
        .hero-badge {
            font-size: 0.62rem !important;
            margin-bottom: 0.2rem !important;
        }
        .hero-title {
            font-size: 1.06rem !important;
            line-height: 1.22 !important;
            letter-spacing: -0.2px !important;
            margin-bottom: 0.15rem !important;
        }
        .hero-subtitle {
            font-size: 0.77rem !important;
            line-height: 1.32 !important;
        }
        [data-testid="stExpander"] summary {
            font-size: 0.84rem !important;
            padding: 0.5rem 0.75rem !important;
            line-height: 1.3 !important;
        }
        .intro-didatica-grid,
        .pricing-grid,
        .feature-grid,
        .apos-grid {
            grid-template-columns: 1fr !important;
            gap: 0.6rem !important;
        }
        .metric-card {
            padding: 0.85rem 0.95rem !important;
        }
        .metric-value {
            font-size: 1.25rem !important;
        }
        .stButton > button,
        .stDownloadButton > button,
        a[data-testid="stBaseLinkButton-secondary"],
        .alert-red-cta {
            width: 100% !important;
            display: block !important;
        }
        [data-testid="stTabs"] [role="tablist"] {
            overflow-x: auto !important;
            flex-wrap: nowrap !important;
            -webkit-overflow-scrolling: touch;
        }
        [data-testid="stTabs"] button[role="tab"] {
            white-space: nowrap !important;
            font-size: 0.8rem !important;
            padding: 0.45rem 0.65rem !important;
        }
        .floating-container {
            bottom: 20px !important;
            right: 12px !important;
            gap: 6px !important;
        }
        .float-btn {
            padding: 7px 12px !important;
            font-size: 0.76rem !important;
            gap: 5px !important;
        }
        .st-key-caixa_lateral_inss {
            top: 12px !important;
            right: 10px !important;
            left: 10px !important;
            width: auto !important;
            max-width: none !important;
            max-height: calc(100vh - 24px) !important;
        }
    }
</style>
""", unsafe_allow_html=True)

_logo_b64 = ""
if LOGO_SITE and os.path.exists(LOGO_SITE):
    with open(LOGO_SITE, "rb") as _f_logo:
        _logo_b64 = base64.b64encode(_f_logo.read()).decode("utf-8")

_img_hero_html = (
    f'<img src="data:image/png;base64,{_logo_b64}" class="hero-logo" style="width:76px; height:76px; border-radius:10px; border:1.5px solid #C59B27; flex-shrink:0;" />'
    if _logo_b64 else ""
)

st.markdown(f"""
<div id="topo-pagina" class="hero-box">
    {_img_hero_html}
    <div>
        <div class="hero-badge">Auditoria Previdenciária Automatizada</div>
        <h1 class="hero-title">Descubra quando você se aposenta, quanto vai receber e se há erros no seu CNIS (INSS)</h1>
        <p class="hero-subtitle">Envie o extrato do Meu INSS (<strong>CNIS</strong>) e receba em segundos uma auditoria completa do seu tempo de contribuição, falhas ocultas do INSS e simulação de valor — antes de protocolar seu pedido.</p>
    </div>
</div>
<div class="intro-didatica-grid">
    <div class="intro-didatica-card">
        <div class="intro-didatica-title">📄 1. O que é o CNIS?</div>
        <p class="intro-didatica-text">É o seu <strong>extrato oficial de empregos e salários</strong> no Meu INSS. Se houver um erro ali, o INSS pode cortar seu tempo ou pagar menos.</p>
    </div>
    <div class="intro-didatica-card">
        <div class="intro-didatica-title">🔍 2. O que auditamos?</div>
        <p class="intro-didatica-text">Verificamos cada vínculo, corrigimos períodos sobrepostos e simulamos <strong>Regra Comum, Insalubridade (PPP) e PCD / TEA</strong>.</p>
    </div>
    <div class="intro-didatica-card">
        <div class="intro-didatica-title">📊 3. O que você recebe?</div>
        <p class="intro-didatica-text"><strong>Prévia grátis na hora</strong> + Dossiê completo em <strong>PDF e Excel</strong> com o passo a passo exato para regularizar pendências no Meu INSS.</p>
    </div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    _img_side_html = (
        f'<img src="data:image/png;base64,{_logo_b64}" style="width:54px; height:54px; border-radius:10px; border:1.5px solid #C59B27; flex-shrink:0;" />'
        if _logo_b64 else ""
    )
    st.markdown(f"""
    <div style="display:flex; align-items:center; gap:0.75rem; padding-bottom:0.85rem; margin-bottom:0.85rem; border-bottom:1.5px solid rgba(197, 155, 39, 0.45);">
        {_img_side_html}
        <div style="line-height:1.25;">
            <div style="color:#F3D06B; font-size:0.72rem; font-weight:700; text-transform:uppercase; letter-spacing:0.5px;">Auditoria Oficial</div>
            <div style="color:#FFFFFF; font-size:0.95rem; font-weight:800;">Inteligência Previdenciária</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    acesso_supabase = renderizar_painel_acesso(chave_prefixo="side")
    _renderizar_bloco_esqueci_senha("side")

    st.markdown(
        """
        <div class="tv-video-card desktop-only-block">
            <div class="tv-video-title">📺 Passo a passo em vídeo</div>
            <div class="tv-video-wrapper">
                <iframe
                    src="https://www.youtube-nocookie.com/embed/hoW5JgYiT3k?rel=0&modestbranding=1"
                    title="Como acessar e extrair relatórios - Inteligência Previdenciária"
                    allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                    allowfullscreen
                ></iframe>
            </div>
            <div class="tv-video-caption">
                Assista aqui ou expanda em tela cheia.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<hr style="margin: 0.45rem 0 0.55rem 0; border-color: rgba(197, 155, 39, 0.35);">', unsafe_allow_html=True)
    st.markdown("### ⚙️ Configure seu Perfil")
    sexo = st.selectbox("Sexo biológico (Regra INSS):", options=["M", "F"], format_func=lambda x: "Masculino" if x == "M" else "Feminino")

    st.markdown('<div class="sidebar-card"><div class="sidebar-title">1. Ambiente de Trabalho</div></div>', unsafe_allow_html=True)
    ambiente = st.radio(
        "Selecione sua atuação predominante:",
        options=["Administrativo / Escritório", "Operacional / Área de Risco (Insalubridade/Periculosidade)"],
        index=0,
        label_visibility="collapsed"
    )
    ambiente_operacional = (ambiente == "Operacional / Área de Risco (Insalubridade/Periculosidade)")

    st.markdown('<div class="sidebar-card"><div class="sidebar-title">2. Enquadramento PCD / TEA</div></div>', unsafe_allow_html=True)
    possui_pcd = st.checkbox("Possui deficiência / TEA (LC 142/2013)?", value=False)
    st.caption("Marque se possui laudo médico de deficiência física, sensorial, intelectual ou TEA.")

    with st.expander("🔑 Possui Cupom ou Código VIP?"):
        codigo_digitado = st.text_input("Digite seu cupom ou código:", placeholder="Insira seu cupom aqui...", label_visibility="collapsed").strip().upper()
        if st.button("Ativar Código", use_container_width=True):
            if codigo_digitado in CODIGOS_PASSE_ILIMITADO:
                st.session_state["plano_ativo"] = "ILIMITADO"
                st.success("Passe Ilimitado ativado!")
            elif codigo_digitado in CODIGOS_DOSSIE_AVULSO:
                st.session_state["plano_ativo"] = "DOSSIE"
                st.success("Dossiê Completo ativado!")
            elif codigo_digitado in CODIGOS_BRINDE_GRATIS:
                st.session_state["plano_ativo"] = "BRINDE"
                st.success("🎁 Cortesia de 1 Dossiê Completo ativada!")
            elif codigo_digitado in CODIGOS_DESCONTO_50:
                st.session_state["desconto_50"] = True
                st.success("🎉 Cupom de 50% OFF aplicado!")
            else:
                ok_cupom, msg_cupom = _tentar_resgatar_cupom_unico_supabase(
                    codigo_digitado,
                    acesso_supabase.get("email"),
                )
                if ok_cupom:
                    st.session_state["plano_ativo"] = "BRINDE"
                    st.success(f"🎁 {msg_cupom}")
                    st.rerun()
                else:
                    st.error(msg_cupom)

    st.markdown(
        '<div class="security-badge">'
        '<strong>🔒 Privacidade &amp; Segurança LGPD</strong><br>'
        'Processamento 100% isolado em memória. Nenhum dado pessoal ou PDF fica gravado em disco.'
        '</div>',
        unsafe_allow_html=True,
    )

modo_pago = acesso_supabase["tem_acesso_completo"] or (st.session_state["plano_ativo"] in ("DOSSIE", "ILIMITADO", "BRINDE"))
email_logado = acesso_supabase.get("email")

if modo_pago:
    dias_restantes_plano = (
        acesso_supabase.get("dias_restantes")
        or acesso_supabase.get("dias_disponiveis")
        or acesso_supabase.get("dias")
    )
    tipo_acesso_sup = str(acesso_supabase.get("tipo_acesso") or "").upper()
    if dias_restantes_plano is not None:
        st.info(f"✅ **Acesso Ativo:** você possui **{dias_restantes_plano} dia(s) disponível(is)** no seu plano. Envie o PDF do CNIS abaixo para liberar os serviços e baixar o Dossiê em PDF e Excel.")
    elif tipo_acesso_sup in ("PASSE_7D", "PASSE_30D", "ILIMITADO") or st.session_state.get("plano_ativo") == "ILIMITADO":
        prazo_txt = "7 dias" if tipo_acesso_sup == "PASSE_7D" else ("30 dias" if tipo_acesso_sup == "PASSE_30D" else "ilimitado")
        st.info(f"✅ **Passe Ativo ({prazo_txt}):** todos os serviços e downloads em PDF e Excel estão liberados para o seu CNIS.")
    else:
        st.info("✅ **Dossiê Completo Liberado:** envie o PDF do CNIS abaixo e clique em **'🚀 Executar Auditoria e Gerar Dossiê Completo'** para destravar os serviços e baixar o **PDF + Excel**.")

st.markdown(
    '<div class="lgpd-upload-header">'
    '<span class="lgpd-upload-title">📤 1º Passo: Envie o PDF do seu CNIS (Diagnóstico Grátis)</span>'
    '<span class="lgpd-pill-trigger">🔒 100% em memória · LGPD</span>'
    '</div>',
    unsafe_allow_html=True,
)
arquivo_pdf = st.file_uploader("Selecione o arquivo PDF do extrato CNIS baixado do Meu INSS:", type=["pdf"], label_visibility="collapsed")

with st.expander("📌 Não tem o PDF do CNIS agora? Veja como baixar no Meu INSS (1 minuto)", expanded=False):
    st.markdown("""
    1. **Acesse o Meu INSS:** Entre no app **Meu INSS** ou em [meu.inss.gov.br](https://meu.inss.gov.br) com sua conta **Gov.br**.
    2. **Busque o Extrato:** Toque em **"Extratos e Comprovantes"** → **"Extrato de Contribuições (CNIS)"**.
    3. **Baixe Completo:** Role até o fim, toque em **"Baixar Documento"** e escolha **"Vínculos, Contribuições e Remunerações"**.
    """)

with st.container(key="menu_celular"):
    label_menu_mob = (
        f"👤 Conta conectada ({email_logado}) · Ajustar Perfil"
        if email_logado
        else "🔐 Entrar / Criar Conta Grátis (ou configurar Sexo / PCD)"
    )
with st.expander(label_menu_mob, expanded=st.session_state.get("abrir_acesso_mobile", False)):
    acesso_mob = renderizar_painel_acesso(chave_prefixo="mob")
    _renderizar_bloco_esqueci_senha("mob")
    if acesso_mob["tem_acesso_completo"]:
        modo_pago = True
        email_logado = acesso_mob.get("email")
    elif acesso_mob.get("email") and not email_logado:
        email_logado = acesso_mob.get("email")

    st.markdown("---")
    sexo_mob = st.selectbox(
        "Sexo biológico (Regra INSS):",
        options=["M", "F"],
        index=0 if sexo == "M" else 1,
        format_func=lambda x: "Masculino" if x == "M" else "Feminino",
        key="mob_sexo"
    )
    if sexo_mob != sexo:
        sexo = sexo_mob

    st.markdown("**Ambiente de Trabalho**")
    amb_mob = st.radio(
        "Ambiente de Trabalho predominante:",
        options=["Administrativo / Escritório", "Operacional / Área de Risco (Insalubridade/Periculosidade)"],
        index=1 if ambiente_operacional else 0,
        label_visibility="collapsed",
        key="mob_amb"
    )
    ambiente_operacional = (amb_mob == "Operacional / Área de Risco (Insalubridade/Periculosidade)")

    st.markdown("**Enquadramento PCD / TEA**")
    possui_pcd = st.checkbox("Possui deficiência / TEA (LC 142/2013)?", value=possui_pcd, key="mob_pcd")

    st.markdown("**🔑 Cupom ou Código VIP**")
    cod_mob = st.text_input("Cupom ou Código VIP:", placeholder="Insira seu cupom aqui...", label_visibility="collapsed", key="mob_cod").strip().upper()
    if st.button("Ativar Código VIP", use_container_width=True, key="mob_btn"):
        if cod_mob in CODIGOS_PASSE_ILIMITADO:
            st.session_state["plano_ativo"] = "ILIMITADO"
            st.success("Passe Ilimitado ativado!")
            st.rerun()
        elif cod_mob in CODIGOS_DOSSIE_AVULSO:
            st.session_state["plano_ativo"] = "DOSSIE"
            st.success("Dossiê Completo ativado!")
            st.rerun()
        elif cod_mob in CODIGOS_BRINDE_GRATIS:
            st.session_state["plano_ativo"] = "BRINDE"
            st.success("🎁 Cortesia de 1 Dossiê Completo ativada!")
            st.rerun()
        elif cod_mob in CODIGOS_DESCONTO_50:
            st.session_state["desconto_50"] = True
            st.success("🎉 Cupom de 50% OFF aplicado!")
            st.rerun()
        else:
            ok_cupom_mob, msg_cupom_mob = _tentar_resgatar_cupom_unico_supabase(
                cod_mob,
                email_logado,
            )
            if ok_cupom_mob:
                st.session_state["plano_ativo"] = "BRINDE"
                st.success(f"🎁 {msg_cupom_mob}")
                st.rerun()
            else:
                st.error(msg_cupom_mob)

st.markdown(
    """
    <div class="mobile-video-card">
        <div class="mobile-video-title">📱 Veja como usar pelo celular (Passo a Passo)</div>
        <div class="mobile-video-sub">Assista ao vídeo rápido antes de ver seu diagnóstico ou liberar o dossiê.</div>
        <div class="mobile-video-wrapper">
            <iframe
                src="https://www.youtube-nocookie.com/embed/J_jjl1Tk3dc?rel=0&modestbranding=1"
                title="Tutorial Mobile - Inteligência Previdenciária"
                allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                allowfullscreen
            ></iframe>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

preco_avulso_txt = "R$ 9,95 (50% OFF)" if st.session_state["desconto_50"] else "R$ 19,90"

link_avulso_base = LINK_MP_DESCONTO_50 if st.session_state["desconto_50"] else LINK_MP_AVULSO_19
link_avulso_atual = obter_url_checkout_plano("AVULSO", email_logado, link_avulso_base)
link_7d_atual = obter_url_checkout_plano("PASSE_7D", email_logado, LINK_MP_PASSE_7D)
link_30d_atual = obter_url_checkout_plano("PASSE_30D", email_logado, LINK_MP_PASSE_30D)

if arquivo_pdf is not None:
    label_btn = "🔍 Analisar Meu CNIS Agora (Prévia Grátis)" if not modo_pago else "🚀 Executar Auditoria e Gerar Dossiê Completo"
    _, col_btn, _ = st.columns([1, 2, 1])
    with col_btn:
        clicou_analise = st.button(label_btn, type="primary", use_container_width=True)

    if clicou_analise:
        with st.spinner("Processando vínculos, cruzando tetos históricos e auditando indicadores..."):
            pdf_em_memoria = io.BytesIO(arquivo_pdf.getvalue())
            excel_bruto_mem = io.BytesIO()

            parecer_texto = extrair_cnis_v5(
                pdf_em_memoria,
                excel_bruto_mem,
                sexo=sexo,
                ambiente_operacional=ambiente_operacional,
                possui_pcd=possui_pcd
            )

            excel_bruto_mem.seek(0)
            abas_brutas = pd.read_excel(excel_bruto_mem, sheet_name=None, skiprows=1)
            bytes_excel = aplicar_logo_todas_abas_excel(excel_bruto_mem)

            abas = {nome: df.dropna(how="all", axis=1) for nome, df in abas_brutas.items()}
            df_res = abas["2. ⏱️ TEMPO LÍQUIDO"]
            df_fin = abas["5. 💰 VALOR ESTIMADO (RMI)"]

            tmp_pdf = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
            caminho_pdf_relatorio = tmp_pdf.name
            tmp_pdf.close()

            try:
                criar_pdf_executivo(caminho_pdf_relatorio, df_res, df_fin, parecer_texto, abas_completas=abas)
                with open(caminho_pdf_relatorio, "rb") as f_pdf:
                    bytes_pdf = f_pdf.read()
            finally:
                if os.path.exists(caminho_pdf_relatorio):
                    os.remove(caminho_pdf_relatorio)

            if modo_pago and acesso_supabase.get("tipo_acesso") == "AVULSO":
                registrar_uso_credito_avulso(acesso_supabase)

            if st.session_state.get("plano_ativo") == "BRINDE":
                st.session_state["plano_ativo"] = "GRATUITO"

            st.session_state["pdf_dossie_bytes"] = bytes_pdf
            st.session_state["excel_dossie_bytes"] = bytes_excel
            st.session_state["resultado_auditoria"] = {
                "parecer_texto": parecer_texto,
                "abas": abas,
                "bytes_pdf": bytes_pdf,
                "bytes_excel": bytes_excel,
            }

tem_auditoria = "resultado_auditoria" in st.session_state
mostrar_valores_e_planos = modo_pago or (tem_auditoria and st.session_state.get("revelar_preco_dossie", False))

if tem_auditoria:
    res = st.session_state["resultado_auditoria"]
    parecer_texto = res["parecer_texto"]
    abas = res["abas"]
    bytes_pdf = st.session_state.get("pdf_dossie_bytes") or res["bytes_pdf"]
    bytes_excel = st.session_state.get("excel_dossie_bytes") or res["bytes_excel"]
    df_vinculos = abas["1. 📋 CNIS EXTRAÍDO"]
    df_res = abas["2. ⏱️ TEMPO LÍQUIDO"]
    df_fin = abas["5. 💰 VALOR ESTIMADO (RMI)"]
    simulacoes_resumo = _extrair_simulacoes_de_df_res(df_res)
    tempo_liq = str(df_res.loc[df_res["Indicador"] == "TEMPO LÍQUIDO DE CONTRIBUIÇÃO (COMUM)", "Valor"].tolist().pop())
    rmi_comum = str(df_fin.loc[df_fin["Metrica_Financeira"].str.contains("Regra Comum"), "Valor_Estimado"].tolist().pop())
    rmi_pcd = str(df_fin.loc[df_fin["Metrica_Financeira"].str.contains("Aposentadoria PCD"), "Valor_Estimado"].tolist().pop())
    dif_mensal = str(df_fin.loc[df_fin["Metrica_Financeira"].str.contains("Diferença Mensal"), "Valor_Estimado"].tolist().pop())
    tempo_base_str = tempo_liq.split(" — descontados")[0].strip()
    tempo_card = tempo_base_str.split("(").pop().replace(")", "") if "(" in tempo_base_str else tempo_base_str
    faixa_tempo_previa = _formatar_faixa_tempo_previa(tempo_card)
    qtd_alertas = int(df_vinculos["Status_Auditoria"].str.contains("ERRO|ALERTA|ATENÇÃO", na=False).sum())

    col1, col2, col3 = st.columns(3)
    with col1:
        val_c1 = tempo_card if modo_pago else faixa_tempo_previa
        sub_c1 = "Períodos concomitantes já descontados" if modo_pago else "🔒 Total exato bloqueado (faixa estimada)"
        st.markdown(f'<div class="metric-card"><div class="metric-label">Tempo Líquido Apurado</div><div class="metric-value">{val_c1}</div><div class="metric-sub">{sub_c1}</div></div>', unsafe_allow_html=True)
    with col2:
        if modo_pago:
            st.markdown(f'<div class="metric-card"><div class="metric-label">Estimativa Regra Geral</div><div class="metric-value">{rmi_comum}</div><div class="metric-sub">Projeção com coeficiente atual</div></div>', unsafe_allow_html=True)
        else:
            classe_alerta = "danger" if qtd_alertas > 0 else ""
            txt_pend = f"{qtd_alertas} pendência(s) crítica(s)" if qtd_alertas > 0 else "Verificação necessária"
            sub_pend = "⚠️ Risco de perder tempo ou valor no INSS" if qtd_alertas > 0 else "🔒 Auditoria completa bloqueada"
            st.markdown(f'<div class="metric-card {classe_alerta}"><div class="metric-label">🚨 Pendências no CNIS</div><div class="metric-value">{txt_pend}</div><div class="metric-sub">{sub_pend}</div></div>', unsafe_allow_html=True)
    with col3:
        val_c3 = rmi_pcd if modo_pago else "R$ ••••,••"
        sub_c3 = f"{dif_mensal} vs. Regra Geral" if modo_pago else "🔒 Cálculo Regra Geral e PCD bloqueados"
        st.markdown(f'<div class="metric-card highlight"><div class="metric-label">Valor Estimado do Benefício</div><div class="metric-value">{val_c3}</div><div class="metric-sub">{sub_c3}</div></div>', unsafe_allow_html=True)

    if simulacoes_resumo:
        st.markdown("### 🚨 Comparativo por Tipo de Aposentadoria, Valor Estimado e O que Falta")
        cards_apos_html = ['<div class="apos-grid">']
        for row_c in simulacoes_resumo:
            mod_nome = str(row_c.get("Modalidade", ""))
            t_est = str(row_c.get("Tempo_Estimado", "")) if modo_pago else "🔒 Bloqueado na prévia"
            v_est = str(row_c.get("Estimativa_Valor", "")) if modo_pago else "R$ ••••,•• (bloqueado)"
            pend_bruta = str(row_c.get("Pendencias_Criticas", ""))
            if modo_pago:
                itens_p = [p.strip() for p in pend_bruta.split("|") if p.strip()]
            else:
                qtd_p = len([p.strip() for p in pend_bruta.split("|") if p.strip()])
                itens_p = [f"🚨 {qtd_p} pendência(s) / requisito(s) em vermelho — veja no Dossiê Completo"]
            itens_html = "".join(f'<div class="apos-pend-item">• {ip}</div>' for ip in itens_p)
            cards_apos_html.append(textwrap.dedent(f"""
<div class="apos-card">
<div class="apos-title">{mod_nome}</div>
<div class="apos-meta"><strong>⏱️ Tempo / Projeção:</strong> {t_est}</div>
<div class="apos-meta"><strong>💰 Estimativa de Valor:</strong> {v_est}</div>
<div class="apos-pend-title">🔴 Pendências / O que falta:</div>
{itens_html}
</div>
""").strip())
        cards_apos_html.append("</div>")
        st.markdown("".join(cards_apos_html), unsafe_allow_html=True)

    if not modo_pago:
        col_emp = next(
            (c for c in df_vinculos.columns if "empresa" in c.lower() or "empregador" in c.lower() or "nome" in c.lower()),
            df_vinculos.columns[0],
        )
        nomes_empresas_previa = [
            _primeiro_nome_empresa(val) for val in df_vinculos[col_emp].dropna().tolist()
        ]

        if qtd_alertas > 0:
            titulo_alerta_red = f"🚨 ATENÇÃO: Encontramos {qtd_alertas} pendência(s) / inconsistência(s) em {len(df_vinculos)} vínculo(s) do seu CNIS!"
            corpo_alerta_red = (
                "Essas pendências podem fazer o <strong>INSS desconsiderar períodos trabalhados</strong>, travar o seu pedido em exigência "
                "por meses ou reduzir o valor mensal da sua aposentadoria. Os detalhes de <strong>quais empresas estão com problema</strong>, "
                "<strong>qual é o indicador oculto</strong> e <strong>como corrigir cada erro no Meu INSS</strong> estão bloqueados nesta prévia."
            )
        else:
            titulo_alerta_red = f"🚨 ATENÇÃO: Seu CNIS possui {len(df_vinculos)} vínculo(s) que exigem auditoria de indicadores e salários!"
            corpo_alerta_red = (
                "Mesmo sem erro aparente na leitura inicial, vínculos sem data de saída, contribuições abaixo do mínimo ou salários desde 1994 "
                "podem <strong>reduzir o valor do seu benefício no INSS</strong> se não forem conferidos antes do pedido."
            )

        if not st.session_state.get("revelar_preco_dossie"):
            st.markdown(textwrap.dedent(f"""
<div class="alert-red-box">
<div class="alert-red-badge">🚨 Diagnóstico Prévio Concluído</div>
<div class="alert-red-title">{titulo_alerta_red}</div>
<p class="alert-red-text">{corpo_alerta_red}</p>
</div>
""").strip(), unsafe_allow_html=True)
            if st.button("🔓 Ver Opções de Liberação do Dossiê Completo", type="primary", use_container_width=True, key="btn_revelar_preco_pos_previa"):
                st.session_state["revelar_preco_dossie"] = True
                st.rerun()
        elif email_logado:
            st.markdown(textwrap.dedent(f"""
<div class="alert-red-box">
<div class="alert-red-badge">🚨 Alerta Crítico no Extrato CNIS</div>
<div class="alert-red-title">{titulo_alerta_red}</div>
<p class="alert-red-text">{corpo_alerta_red}<br><br>Conta conectada: <strong>{email_logado}</strong>. Desbloqueie agora os <strong>6 serviços completos</strong> (tempo exato, datas, indicadores, plano de ação no INSS e PDF + Excel):</p>
<a href="{link_avulso_atual}" target="_blank" class="alert-red-cta">🔓 Liberar Meu Dossiê Completo Agora (Pix/Cartão) — {preco_avulso_txt}</a>
</div>
""").strip(), unsafe_allow_html=True)
        else:
            st.markdown(textwrap.dedent(f"""
<div class="alert-red-box">
<div class="alert-red-badge">🚨 Alerta Crítico no Extrato CNIS</div>
<div class="alert-red-title">{titulo_alerta_red}</div>
<p class="alert-red-text">{corpo_alerta_red}</p>
<p style="margin:0 0 0.85rem 0; font-size:0.84rem; color:#FFFFFF; background:rgba(0,0,0,0.22); padding:0.65rem 0.8rem; border-radius:8px; border:1px solid rgba(254,202,202,0.4);">
<strong>Passo rápido para desbloquear suas pendências e valores:</strong><br>
1. Crie sua conta grátis (só e-mail e senha).<br>
2. Escolha o <strong>Dossiê Avulso ({preco_avulso_txt})</strong> ou Passe e pague via <strong>Pix ou Cartão</strong>.
</p>
</div>
""").strip(), unsafe_allow_html=True)
            if st.button("🔐 Criar Conta Grátis Agora para Liberar o Dossiê", type="primary", use_container_width=True, key="btn_abrir_conta_alerta"):
                st.session_state["abrir_acesso_mobile"] = True
                st.rerun()

        st.markdown("### 🏢 Vínculos Identificados no seu CNIS (Prévia)")
        st.caption(
            "Mostramos apenas o primeiro nome de cada empregador localizado. "
            "Datas de admissão e demissão, dias totais, dias pré-reforma, potencial especial, status da auditoria e indicadores "
            "são exibidos após a liberação do Dossiê ou Plano."
        )
        for idx_emp, nome_curto in enumerate(nomes_empresas_previa, start=1):
            st.markdown(f"- **{idx_emp}. {nome_curto}** — *Dados completos bloqueados na prévia*")

        st.markdown("---")
        st.markdown("### 🔒 Os 6 Serviços Completos da Sua Auditoria")
        msg_bloqueio_servico = (
            "🔒 Conteúdo bloqueado nesta prévia. Para visualizar esta análise completa — incluindo tempo exato de contribuição, "
            "datas de admissão/demissão, dias totais, dias pré-reforma, potencial especial, status da auditoria, indicadores "
            "e downloads em PDF + Excel — libere o **Dossiê Completo Avulso** ou um dos **Planos (Passe 7 Dias ou Passe 30 Dias)**."
        )

        tab0, tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "📄 1. Parecer Executivo",
            "📋 2. Auditoria de Vínculos",
            "⏱️ 3. Resumo de Tempo",
            "🏭 4. Especial & GILRAT",
            "♿ 5. Enquadramento PCD",
            "💰 6. Memória Financeira",
        ])
        with tab0:
            st.info(msg_bloqueio_servico)
        with tab1:
            if qtd_alertas > 0:
                st.error(
                    f"🚨 **ATENÇÃO: {qtd_alertas} pendência(s) encontrada(s) nos seus vínculos!** "
                    "O detalhamento de cada vínculo com erro, datas de admissão/demissão, indicadores ocultos do INSS e o plano de ação "
                    "para regularizar estão bloqueados nesta prévia."
                )
            else:
                st.info(msg_bloqueio_servico)
        with tab2:
            st.info(f"🔒 Tempo de contribuição estimado na prévia: **{faixa_tempo_previa}**. Para saber o total exato em anos, meses e dias e o detalhamento pré/pós-reforma, libere o Dossiê Completo ou um dos Planos.")
        with tab3:
            st.info(msg_bloqueio_servico)
        with tab4:
            st.info(msg_bloqueio_servico)
        with tab5:
            st.info(msg_bloqueio_servico)
    else:
        if qtd_alertas > 0:
            st.markdown(f"""
            <div class="alert-red-box">
                <div class="alert-red-badge">🚨 Atenção Prioritária no INSS</div>
                <div class="alert-red-title">Detectamos {qtd_alertas} pendência(s) / ponto(s) de atenção no seu CNIS</div>
                <p class="alert-red-text" style="margin-bottom:0;">
                    Confira abaixo na aba <strong>"📋 Auditoria de Vínculos"</strong> e no bloco vermelho do <strong>"📄 Parecer Executivo"</strong> quais empresas apresentam alerta e o passo a passo exato para regularizar no Meu INSS antes de protocolar o pedido.
                </p>
            </div>
            """, unsafe_allow_html=True)

        tab0, tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "📄 Parecer Executivo", "📋 Auditoria de Vínculos", "⏱️ Resumo de Tempo",
            "🏭 Especial & GILRAT", "♿ Enquadramento PCD", "💰 Memória Financeira"
        ])

        with tab0:
            m_seg = re.search(r"Segurado\(a\):\s*([^|\n]+)", parecer_texto)
            m_idade = re.search(r"Idade Atual:\s*([^\n]+)", parecer_texto)
            nome_seg = m_seg.group(1).strip() if m_seg else "SEGURADO AUDITADO"
            idade_seg = m_idade.group(1).strip() if m_idade else "-"

            b1 = re.search(r"1\.\s*TEMPO LÍQUIDO DE CONTRIBUIÇÃO\s*\n(.*?)(?=\n\s*2\.|\n\s*BLOCOS POR TIPO|\Z)", parecer_texto, re.S)
            b2 = re.search(r"2\.\s*PENDÊNCIAS NO MEU INSS\s*\n(.*?)(?=\n\s*BLOCOS POR TIPO|\n\s*3\.|\Z)", parecer_texto, re.S)
            b3 = re.search(r"3\.\s*ANÁLISE ESPECIAL E PCD.*?\n(.*)", parecer_texto, re.S)

            txt_b1 = b1.group(1).strip().replace("\n", "<br>") if b1 else parecer_texto.replace("\n", "<br>")
            txt_b2 = b2.group(1).strip().replace("\n", "<br>") if b2 else "Nenhuma pendência crítica localizada."
            txt_b3 = b3.group(1).strip().replace("\n", "<br>") if b3 else "-"

            c1 = f'<div style="background:#FFFDF5; border:1px solid #E5D39B; border-left:5px solid #C59B27; border-radius:8px; padding:0.9rem 1.1rem; margin-bottom:0.85rem;"><div style="font-size:0.8rem; font-weight:800; color:#3A2C0A; margin-bottom:0.3rem; text-transform:uppercase;"><span style="background:#F8F1DC; color:#3A2C0A; border:1px solid #C59B27; padding:2px 7px; border-radius:4px; font-size:0.7rem; margin-right:6px;">TEMPO COMPROVADO</span>1. Tempo Líquido de Contribuição Apurado</div><div style="font-size:0.88rem; color:#334155; line-height:1.5;">{txt_b1}</div></div>'
            c2 = f'<div style="background:#FDF5F5; border:1px solid #F5D0D0; border-left:5px solid #B92D2D; border-radius:8px; padding:0.9rem 1.1rem; margin-bottom:0.85rem;"><div style="font-size:0.8rem; font-weight:800; color:#B92D2D; margin-bottom:0.3rem; text-transform:uppercase;"><span style="background:#B92D2D; color:#FFFFFF; padding:2px 7px; border-radius:4px; font-size:0.7rem; margin-right:6px;">AÇÃO NECESSÁRIA</span>2. Pendências e Indicadores no Meu INSS</div><div style="font-size:0.88rem; color:#B91C1C; font-weight:600; line-height:1.5;">{txt_b2}</div></div>'
            c3 = f'<div style="background:#FCFBF7; border:1px solid #E8DEC0; border-left:5px solid #C59B27; border-radius:8px; padding:0.9rem 1.1rem;"><div style="font-size:0.8rem; font-weight:800; color:#78550A; margin-bottom:0.3rem; text-transform:uppercase;"><span style="background:#F8F1DC; color:#78550A; border:1px solid #C59B27; padding:2px 7px; border-radius:4px; font-size:0.7rem; margin-right:6px;">ENQUADRAMENTO ESTRATÉGICO</span>3. Análise Especial e Regra PCD (LC 142/2013)</div><div style="font-size:0.88rem; color:#334155; line-height:1.5;">{txt_b3}</div></div>'
            topo_p = f'<div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:0.5rem; background:#F8F1DC; border:1px solid #E5D39B; border-bottom:2px solid #C59B27; border-radius:8px; padding:0.75rem 0.95rem; margin-bottom:1rem;"><div><div style="font-size:0.75rem; font-weight:800; color:#8A6810; text-transform:uppercase; letter-spacing:0.5px;">Parecer Técnico Previdenciário & Auditoria de CNIS</div><div style="font-size:1.1rem; font-weight:800; color:#3A2C0A;">👤 {nome_seg}</div></div><div style="background:#FFFDF5; color:#3A2C0A; padding:0.35rem 0.85rem; border-radius:20px; font-size:0.82rem; font-weight:700; border:1.5px solid #C59B27;">Idade Atual: {idade_seg}</div></div>'
            st.markdown(f'<div style="background:#FFFFFF; border:1.5px solid #E5D39B; border-radius:12px; padding:1.2rem 1.4rem; margin-top:0.4rem; box-shadow:0 4px 12px rgba(197,155,39,0.08);">{topo_p}{c1}{c2}{c3}</div>', unsafe_allow_html=True)

        with tab1:
            _renderizar_tabela_dossie(
                df_vinculos,
                "Auditoria de Vínculos e Indicadores do CNIS",
                "Conferência de datas, remunerações, status e plano de ação no Meu INSS.",
            )
        with tab2:
            _renderizar_tabela_dossie(
                df_res,
                "Resumo de Tempo Líquido e Simulações",
                "Apuração do tempo líquido e projeções por modalidade previdenciária.",
            )
        with tab3:
            _renderizar_tabela_dossie(
                abas["3. ⚠️ APOSENT. ESPECIAL"],
                "Análise de Tempo Especial e GILRAT",
                "Exposição operacional, conversão e orientações sobre PPP.",
            )
        with tab4:
            _renderizar_tabela_dossie(
                abas["4. ♿ REGRA PCD (LC 142)"],
                "Enquadramento PCD e TEA (LC 142/2013)",
                "Comparativo de tempo exigido e tempo restante por grau de deficiência.",
            )
        with tab5:
            _renderizar_tabela_dossie(
                df_fin,
                "Memória Financeira e Estimativa de RMI",
                "Médias salariais desde 07/1994, teto vigente e comparativo de benefício.",
            )

        st.markdown("""
        <div class="save-warning-box">
            <div class="save-warning-badge">⚠️ Salve seus arquivos agora</div>
            <div class="save-warning-title">📥 Baixe e guarde seu dossiê antes de sair ou atualizar a página</div>
            <div style="color:#E2E8F0;">
                Por segurança e privacidade (<strong>LGPD</strong>), a leitura do CNIS é feita em memória e o dossiê gerado aqui <strong>não fica salvo no sistema para reabertura posterior</strong>. Baixe agora o <strong>Relatório Executivo (.pdf)</strong> e a <strong>Planilha Detalhada (.xlsx)</strong> no seu celular ou computador.
            </div>
            <div class="save-warning-support">
                💬 <strong>Suporte:</strong> WhatsApp <strong style="color:#F3D06B; white-space:nowrap;">+55 21 96880-7955</strong> &nbsp;|&nbsp; E-mail: <strong style="color:#F3D06B;">inteligenciaprevidenciariaaudi@gmail.com</strong>
            </div>
        </div>
        """, unsafe_allow_html=True)

        col_dl1, col_dl2, col_dl3 = st.columns(3)
        with col_dl1:
            st.download_button(
                label="📑 Baixar Relatório Executivo (.pdf)",
                data=bytes_pdf,
                file_name="Relatorio_Executivo_Previdenciario.pdf",
                mime="application/pdf",
                key="dl_pdf_dossie",
                use_container_width=True
            )
        with col_dl2:
            st.download_button(
                label="📊 Baixar Planilha Detalhada (.xlsx)",
                data=bytes_excel,
                file_name="Dossie_Auditoria_INSS.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_excel_dossie",
                use_container_width=True
            )
            st.caption("💡 Dica: Ao abrir a planilha no Excel, clique nas **abas coloridas** na parte inferior da tela para ver cada módulo.")
        with col_dl3:
            texto_bruto = (
                f"Olá! Acabei de gerar minha Auditoria Previdenciária "
                f"(Tempo Líquido: {tempo_card} | Potencial PCD: {rmi_pcd}) "
                f"e gostaria de agendar uma análise com o escritório parceiro."
            )
            params_whats = urllib.parse.urlencode({"text": texto_bruto})
            link_whats = f"https://wa.me/{WHATSAPP_NUMERO}?{params_whats}"

            st.link_button(
                label="⚖️ Enviar para Escritório Parceiro",
                url=link_whats,
                use_container_width=True,
            )

if mostrar_valores_e_planos:
    if email_logado:
        cta_avulso_html = f'<a href="{link_avulso_atual}" target="_blank" class="plan-cta cta-outline">⚡ Liberar Dossiê (Pix ou Cartão)</a>'
        cta_passes_html = f'<a href="{link_7d_atual}" target="_blank" class="plan-cta cta-gold">⚡ Passe 7 Dias — R$ 39,90 (Pix/Cartão)</a><a href="{link_30d_atual}" target="_blank" class="plan-cta cta-gold-outline">👑 Passe 30 Dias — R$ 69,90 (Pix/Cartão)</a>'
    else:
        cta_avulso_html = '<a href="?abrir_conta=1#topo-pagina" target="_self" class="plan-cta cta-outline">🔐 Criar Conta Grátis para Pagar</a>'
        cta_passes_html = '<a href="?abrir_conta=1#topo-pagina" target="_self" class="plan-cta cta-gold">🔐 Criar Conta Grátis para Pagar</a>'

    st.markdown(f"""
    <div style="font-size: 1.05rem; font-weight: 700; color: #0F293A; margin-top: 0.9rem;">💎 Escolha o Plano Ideal (Liberação Automática via Pix ou Cartão)</div>
    <div class="pricing-grid">
        <div class="plan-card">
            <div>
                <div class="plan-top"><span class="plan-name" style="color:#0F293A;">Diagnóstico Inicial</span></div>
                <div class="plan-price" style="color:#0F293A;">Grátis <span>/ prévia</span></div>
                <div class="dossie-pill-hint">✦ Teste antes com seu PDF</div>
                <ul class="plan-list" style="color:#334155;">
                    <li>✅ Tempo de contribuição INSS estimado e Informações básicas das empresas</li>
                    <li>✅ Contagem de vínculos e alertas detectados</li>
                    <li>❌ Tempo exato, datas, indicadores, 6 serviços e PDF/Excel</li>
                </ul>
            </div>
            <div style="text-align:center; font-size:0.78rem; color:#64748B; font-weight:600; padding:0.45rem; background:#F1F5F9; border-radius:6px;">Ativo — Envie seu PDF acima</div>
        </div>
        <div class="plan-card">
            <div>
                <div class="plan-top"><span class="plan-name" style="color:#0F293A;">Dossiê Completo Avulso</span></div>
                <div class="plan-price" style="color:#0F293A;">{preco_avulso_txt} <span>/ único</span></div>
                <div class="dossie-pill-hint">✦ Raio-X completo antes do pedido</div>
                <ul class="plan-list" style="color:#334155;">
                    <li>✅ Plano de ação (como corrigir erros no Meu INSS)</li>
                    <li>✅ Cálculo RMI (1994–2026), Especial e PCD</li>
                    <li>✅ Download PDF Executivo + Planilha Excel</li>
                </ul>
            </div>
            {cta_avulso_html}
        </div>
        <div class="plan-card featured">
            <div>
                <div class="plan-top">
                    <span class="plan-name">Passe Ilimitado</span>
                    <span class="plan-badge">Mais Escolhido</span>
                </div>
                <div class="plan-price" style="color:#F3D06B;">R$ 39,90 <span>/ 7d ou R$ 69,90 / 30d</span></div>
                <div class="dossie-pill-hint">✦ Simulações ilimitadas</div>
                <ul class="plan-list" style="color:#E2E8F0;">
                    <li>✅ <strong>Simulações e PDFs/Excel ilimitados</strong></li>
                    <li>✅ Teste cenários (PCD, Especial, futuro)</li>
                    <li>✅ Inclua CNIS de familiares ou clientes no mesmo passe</li>
                </ul>
            </div>
            <div>
                {cta_passes_html}
            </div>
        </div>
    </div>
    <div style="background-color:#EFF6FF; border:1px solid #BFDBFE; border-left:4px solid #0F293A; color:#0F293A; padding:0.65rem 0.9rem; border-radius:8px; font-size:0.83rem; margin-bottom:0.8rem;">
        💡 <strong>Liberação automática:</strong> Crie sua conta gratuita antes de pagar e conclua o Pix ou Cartão no Mercado Pago. A confirmação é automática (geralmente em poucos minutos, prazo máximo bancário de 1 hora) — clique em <strong>"🔄 Atualizar"</strong> na sua conta para conferir o saldo.
    </div>
    """, unsafe_allow_html=True)

with st.expander("📋 O que está incluso nos 6 Módulos do Dossiê e por que não usar ChatGPT?", expanded=False):
    st.markdown("""
    <div style="background:#FFFDF5; border:1px solid #C59B27; border-left:4px solid #0F293A; border-radius:8px; padding:0.7rem 0.9rem; margin-bottom:0.75rem; font-size:0.84rem; color:#0F293A; line-height:1.45;">
        <strong>🛡️ Por que não usar ChatGPT ou IAs genéricas para ler seu CNIS?</strong><br>
        Ferramentas genéricas de texto costumam errar datas, ignorar indicadores ocultos do INSS (como <em>PREC-MENOR-MIN</em>, <em>IEAN</em> e <em>PEXT</em>) e somar períodos concomitantes de forma incorreta. Aqui, cada vínculo e remuneração passa por <strong>regras determinísticas da legislação previdenciária</strong> com sigilo total (LGPD).
    </div>
    <div class="feature-grid">
        <div class="feature-card">
            <div class="feature-title">📄 1. Parecer Executivo</div>
            <p class="feature-desc">Diagnóstico jurídico-técnico com riscos, pendências críticas e plano de ação no Meu INSS.</p>
        </div>
        <div class="feature-card">
            <div class="feature-title">📋 2. Auditoria de Vínculos</div>
            <p class="feature-desc">Varredura de indicadores ocultos do INSS, faltas de baixa e guias concomitantes.</p>
        </div>
        <div class="feature-card">
            <div class="feature-title">⏱️ 3. Tempo & Modalidades</div>
            <p class="feature-desc">Tempo líquido exato e simulação de <strong>Pontos, Idade Progressiva e Aposentadoria por Idade</strong>.</p>
        </div>
        <div class="feature-card">
            <div class="feature-title">🏭 4. Especial (Risco)</div>
            <p class="feature-desc">Identifica períodos operacionais até 2019 (fator 1.4 H / 1.2 M) e orienta PPP/GILRAT.</p>
        </div>
        <div class="feature-card">
            <div class="feature-title">♿ 5. Enquadramento PCD</div>
            <p class="feature-desc">Simula LC 142/2013 (incl. TEA Nível 1) nos graus grave, moderado e leve sem idade mínima.</p>
        </div>
        <div class="feature-card">
            <div class="feature-title">💰 6. Memória Financeira</div>
            <p class="feature-desc">Atualiza salários desde 07/1994 e compara Regra Geral vs. 80% maiores na Regra PCD.</p>
        </div>
    </div>
    """, unsafe_allow_html=True)

with st.expander("❓ Perguntas Frequentes (Dúvidas sobre CNIS, PCD, LGPD e Planos)", expanded=False):
    st.markdown("""
    **Por que auditar o CNIS antes de pedir a aposentadoria?**
    Evita indeferimentos, exigências demoradas no INSS e perda de tempo de contribuição ou salários menores que o devido.

    **Qual a diferença entre Cálculo e Planejamento Previdenciário?**
    O cálculo apura seu tempo líquido e o valor estimado do benefício desde julho de 1994. O planejamento compara todas as modalidades aplicáveis ao seu perfil (**Pontos, Idade Progressiva, Idade, Especial/PPP e PCD pela LC 142/2013**).

    **Tenho diagnóstico de TEA (Autismo) ou outra deficiência. O sistema calcula a regra PCD?**
    Sim. Ao marcar **"Possui deficiência / TEA (LC 142/2013)"**, o sistema simula os graus leve (como TEA Nível 1), moderado e grave sem idade mínima e calcula 100% da média dos 80% maiores salários.

    **Meus dados pessoais e meu CNIS estão seguros (LGPD)?**
    Sim. O processamento ocorre 100% em memória apenas durante a leitura. Nenhum PDF enviado fica gravado no disco do servidor.
    """)

with st.expander("📚 Referência Rápida: Indicadores INSS, Regras de Aposentadoria e Dúvidas sobre o CNIS", expanded=False):
    col_ref1, col_ref2, col_ref3 = st.columns(3)
    with col_ref1:
        st.info("**1. Pendências e Indicadores no Extrato**\n\nReferência sobre alertas como **PREC-MENOR-MIN**, **PEXT**, **IEAN**, **IREM-INDPEND** e vínculos sem data de encerramento.")
    with col_ref2:
        st.warning("**2. Regras PCD / TEA (LC 142/2013) e Transição**\n\nCritérios gerais de tempo de contribuição, deficiência/TEA pela **LC 142/2013**, conversão de tempo especial até 13/11/2019 e regras de transição.")
    with col_ref3:
        st.info("**3. Memória de Cálculo e Exportação**\n\nComo funciona a leitura do CNIS, o cálculo de RMI desde 07/1994 e a exportação dos relatórios em PDF e Excel.")

    st.markdown("""
    **O que significa PREC-MENOR-MIN no extrato CNIS?**
    O indicador **PREC-MENOR-MIN** aponta que a contribuição recolhida naquele mês ficou abaixo do salário mínimo nacional vigente (comum em trabalho intermitente, trabalho parcial, MEI ou demissões no início do mês). Desde a Reforma da Previdência (EC 103/2019), competências abaixo do mínimo **não contam como tempo de contribuição nem carência**, a menos que o segurado faça o agrupamento de competências, utilize excedente de outro mês do mesmo ano ou pague o DARF de complementação.

    **O que significa PEXT (Pendência de Vínculo Extemporâneo) no CNIS?**
    O código **PEXT** indica que o vínculo empregatício ou a data de início/término foi incluído ou alterado fora do prazo legal pelo empregador (por exemplo, via GFIP ou eSocial retroativo). O INSS bloqueia automaticamente o cômputo desse período até que o segurado apresente provas contemporâneas como Carteira de Trabalho (CTPS), ficha de registro, contracheques ou extrato analítico do FGTS.

    **O que significa IEAN no CNIS e como ele aumenta o tempo de aposentadoria?**
    A sigla **IEAN** significa *Indicador de Exposição a Agentes Nocivos*. Quando aparece no CNIS, sinaliza que a empresa informou exposição a agentes insalubres, químicos, físicos ou biológicos (códigos GFIP 01 a 04). Para períodos trabalhados até **13/11/2019**, esse tempo especial pode ser convertido em tempo comum com acréscimo de **40% para homens (fator 1.4)** e **20% para mulheres (fator 1.2)**, mediante apresentação do PPP (Perfil Profissiográfico Previdenciário).

    **O que significam IREM-INDPEND, PREM-FAP e vínculo sem data fim no CNIS?**
    * **IREM-INDPEND:** Indica remuneração com indicador de pendência — o salário aparece no extrato, mas pode ser ignorado no cálculo da média se não for comprovado.
    * **PREM-FAP:** Remuneração informada acima do teto previdenciário ou com divergência de recolhimento patronal, exigindo conferência no cálculo da RMI.
    * **Vínculo sem data de encerramento (Data Fim em branco):** Quando o empregador não enviou a baixa no eSocial/CAGED, o sistema do INSS pode travar a análise do tempo total até que a baixa seja comprovada com CTPS ou TRCT.

    **Como funciona a aposentadoria da Pessoa com Deficiência ou TEA (LC 142/2013)?**
    Segurados com deficiência física, sensorial, intelectual ou **Transtorno do Espectro Autista (TEA)** possuem regras próprias pela **LC 142/2013**, sem exigência de idade mínima na modalidade por tempo de contribuição e com cálculo mais vantajoso (**100% da média dos 80% maiores salários** desde julho de 1994, sem aplicação do redutor de 60% + 2% da Reforma):
    * **Grau Leve (ex.: TEA Nível 1):** 33 anos de contribuição (homem) ou 28 anos (mulher).
    * **Grau Moderado:** 29 anos de contribuição (homem) ou 24 anos (mulher).
    * **Grau Grave:** 25 anos de contribuição (homem) ou 20 anos (mulher).
    * **Por Idade PCD:** 60 anos (homem) ou 55 anos (mulher), com mínimo de 15 anos de contribuição na condição de pessoa com deficiência.

    **Como funcionam as regras de transição e o cálculo de RMI desde julho de 1994?**
    Para quem já contribuía antes de 13/11/2019, a auditoria projeta a elegibilidade nas regras vigentes e apura a média salarial atualizada monetariamente desde 07/1994 com aplicação do teto vigente e exportação em PDF e Excel:
    * **Regra de Pontos:** Soma da idade com o tempo líquido de contribuição (mínimo de 35 anos de contribuição para homens e 30 anos para mulheres).
    * **Idade Mínima Progressiva:** Exige 35 anos de contribuição (homem) ou 30 anos (mulher) somados à idade mínima progressiva anual.
    * **Pedágio de 50% e Pedágio de 100%:** Aplicáveis a quem estava a menos de 2 anos de se aposentar em 2019 (50%) ou para quem busca escapar do fator previdenciário com integralidade da média (100%).
    * **Aposentadoria por Idade Urbana:** 65 anos para homens e 62 anos para mulheres, com no mínimo 15 anos de contribuição e 180 meses de carência.

    **Como baixar o extrato CNIS completo no Meu INSS para fazer a auditoria?**
    Acesse o aplicativo ou site **Meu INSS** com sua conta Gov.br, toque em **"Extratos e Comprovantes"** → **"Extrato de Contribuições (CNIS)"**, role até o final da página, clique em **"Baixar Documento"** e selecione obrigatoriamente a opção **"Vínculos, Contribuições e Remunerações"** em PDF.

    **Como o sistema trata vínculos concomitantes (dois empregos ao mesmo tempo)?**
    Quando o segurado trabalha em duas empresas simultaneamente, o tempo corrido não é contado em dobro (dias sobrepostos são descontados para apurar o tempo líquido real), mas as **remunerações concomitantes são somadas** mês a mês até o limite do teto previdenciário vigente, aumentando o valor final da aposentadoria.
    """)

st.markdown("""
<div style="margin: 1rem 0 0.4rem 0; padding: 0.75rem 1rem; background: #F8FAFC; border: 1px solid #E2E8F0; border-left: 4px solid #C59B27; border-radius: 8px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 0.65rem; font-size: 0.82rem; color: #334155;">
    <div>
        Desenvolvido e mantido por <strong style="color: #0F293A;">Neivaldo Sá</strong> — projeto <strong>Inteligência Previdenciária &amp; Auditoria</strong>.
    </div>
    <div style="display: flex; flex-wrap: wrap; gap: 0.85rem; align-items: center; font-weight: 700;">
        <a href="https://www.linkedin.com/in/neivaldo-barbosa-de-s%C3%A1-4867ba33" target="_blank" rel="noopener noreferrer" style="color: #0F293A; text-decoration: none;">🔗 LinkedIn</a>
        <a href="https://youtube.com/@inteligenciaprevidenciaria?si=tkod5mz26BJOcpkB" target="_blank" rel="noopener noreferrer" style="color: #0F293A; text-decoration: none;">▶️ YouTube (@inteligenciaprevidenciaria)</a>
    </div>
</div>
""", unsafe_allow_html=True)

components.html("""
<script>
  var _timerAltura = null;
  var _ultimaAlturaEnviada = 0;

  function limparRodapeENotificarAltura() {
    try {
      var doc = window.parent.document;
      if (!doc || !doc.body) return;

      var seletoresOcultar = [
        'footer',
        '[data-testid="stBottom"]',
        '[data-testid="stBottomBlockContainer"]',
        '[data-testid="stToolbarActions"]',
        '[data-testid="stDecoration"]',
        '[data-testid="stStatusWidget"]',
        '[data-testid="stAppDeployButton"]',
        '[class*="viewerBadge"]',
        '[class*="StatusWidget"]'
      ];
      seletoresOcultar.forEach(function(sel) {
        doc.querySelectorAll(sel).forEach(function(el) {
          el.style.setProperty('display', 'none', 'important');
          el.style.setProperty('visibility', 'hidden', 'important');
          el.style.setProperty('height', '0px', 'important');
          el.style.setProperty('max-height', '0px', 'important');
          el.style.setProperty('min-height', '0px', 'important');
          el.style.setProperty('margin', '0px', 'important');
          el.style.setProperty('padding', '0px', 'important');
        });
      });

      doc.querySelectorAll('a, button, div, span').forEach(function(el) {
        var txt = (el.textContent || '').trim();
        if (txt === 'Built with Streamlit' || txt === 'Fullscreen' || txt.indexOf('Built with Streamlit') === 0) {
          el.style.setProperty('display', 'none', 'important');
          el.style.setProperty('visibility', 'hidden', 'important');
          var pai = el.parentElement;
          if (pai && pai.children.length === 1 && !pai.closest('.block-container') && !pai.closest('section[data-testid="stSidebar"]')) {
            pai.style.setProperty('display', 'none', 'important');
            pai.style.setProperty('height', '0px', 'important');
          }
        }
      });

      var scrollY = window.parent.scrollY || window.parent.pageYOffset || 0;
      var maxBottom = 0;

      var blockContainer = doc.querySelector('.block-container');
      if (blockContainer) {
        var filhosVisiveis = Array.from(blockContainer.children).filter(function(child) {
          var estilo = window.parent.getComputedStyle(child);
          return estilo.display !== 'none' && estilo.visibility !== 'hidden' && child.offsetHeight > 0;
        });
        var ultimoFilho = filhosVisiveis.length ? filhosVisiveis[filhosVisiveis.length - 1] : blockContainer;
        var rectMain = ultimoFilho.getBoundingClientRect();
        maxBottom = Math.max(maxBottom, rectMain.bottom + scrollY);
      }

      var sideEl = doc.querySelector('section[data-testid="stSidebar"]');
      if (sideEl && window.parent.innerWidth > 768) {
        var sideContent = sideEl.querySelector('div[data-testid="stSidebarUserContent"]') || sideEl.firstElementChild || sideEl;
        var rectSide = sideContent.getBoundingClientRect();
        maxBottom = Math.max(maxBottom, rectSide.bottom + scrollY);
      }

      var altura = Math.ceil(maxBottom + 16);
      if (altura > 320 && Math.abs(altura - _ultimaAlturaEnviada) > 8) {
        _ultimaAlturaEnviada = altura;
        window.parent.postMessage({ type: 'STREAMLIT_HEIGHT', height: altura }, '*');
      }
    } catch (e) {}
  }

  function agendarMedicaoAltura() {
    if (_timerAltura) clearTimeout(_timerAltura);
    _timerAltura = setTimeout(limparRodapeENotificarAltura, 220);
  }

  agendarMedicaoAltura();
  setTimeout(limparRodapeENotificarAltura, 600);
  setTimeout(limparRodapeENotificarAltura, 1500);

  if (window.parent && window.parent.document && window.parent.document.body && typeof MutationObserver !== 'undefined') {
    new MutationObserver(agendarMedicaoAltura).observe(
      window.parent.document.body,
      { childList: true, subtree: true }
    );
  }
  if (window.parent) {
    window.parent.addEventListener('resize', agendarMedicaoAltura);
  }
</script>
""", height=0, width=0)

if st.session_state.get("gaveta_ia_aberta"):
    with st.container(key="caixa_lateral_inss"):
        col_ia_tit, col_ia_fechar = st.columns([5, 1])
        with col_ia_tit:
            st.markdown(
                '<div style="display:flex; align-items:center; gap:6px; color:#F3D06B; font-weight:800; font-size:0.95rem;">'
                '<span style="background:#C59B27; color:#0F293A; border-radius:6px; padding:1px 6px; font-size:0.8rem;">✦</span>'
                '<span>Dúvidas INSS • Gemini</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            st.caption("Conversa com Gemini — cálculo exato no motor do CNIS.")
        with col_ia_fechar:
            if st.button("✕", key="btn_fechar_gaveta_ia", use_container_width=True):
                st.session_state["gaveta_ia_aberta"] = False
                st.rerun()

        c_rap1, c_rap2, c_rap3 = st.columns([2, 2, 1.3])
        with c_rap1:
            if st.button("Como baixar CNIS?", key="ia_rap_cnis", use_container_width=True):
                perg = "Como baixar o CNIS completo no Meu INSS?"
                resp = _responder_duvida_inss(perg, st.session_state["mensagens_ia"])
                st.session_state["mensagens_ia"].append({"role": "user", "content": perg})
                st.session_state["mensagens_ia"].append({"role": "assistant", "content": resp})
                st.rerun()
        with c_rap2:
            if st.button("Regra PCD / TEA", key="ia_rap_pcd", use_container_width=True):
                perg = "Como funciona a aposentadoria PCD e TEA pela LC 142/2013?"
                resp = _responder_duvida_inss(perg, st.session_state["mensagens_ia"])
                st.session_state["mensagens_ia"].append({"role": "user", "content": perg})
                st.session_state["mensagens_ia"].append({"role": "assistant", "content": resp})
                st.rerun()
        with c_rap3:
            if st.button("Limpar", key="ia_limpar_chat", use_container_width=True):
                st.session_state["mensagens_ia"] = [
                    {
                        "role": "assistant",
                        "content": "✦ **Gemini** aqui! Posso conversar sobre dúvidas de **CNIS**, pendências no INSS, tempo concomitante, aposentadoria especial ou regra PCD (LC 142/2013). *(O cálculo oficial do seu extrato continua no motor da página.)*"
                    }
                ]
                st.rerun()

        for msg in st.session_state["mensagens_ia"][-8:]:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])

        with st.form("form_gaveta_ia", clear_on_submit=True):
            pergunta_ia = st.text_input(
                "Sua dúvida sobre CNIS ou INSS:",
                placeholder="Ex.: O que significa PREC-MENOR-MIN?",
                key="input_gaveta_ia",
            )
            enviou_ia = st.form_submit_button("Enviar", type="primary", use_container_width=True)

        if enviou_ia:
            if pergunta_ia.strip():
                perg_limpa = pergunta_ia.strip()
                resp = _responder_duvida_inss(perg_limpa, st.session_state["mensagens_ia"])
                st.session_state["mensagens_ia"].append({"role": "user", "content": perg_limpa})
                st.session_state["mensagens_ia"].append({"role": "assistant", "content": resp})
                st.rerun()
            else:
                st.warning("Digite uma dúvida antes de enviar.")

if st.query_params.get("abrir_ia") == "1":
    st.query_params.pop("abrir_ia", None)
    st.session_state["gaveta_ia_aberta"] = True
    st.rerun()

params_sup = urllib.parse.urlencode({"text": "Olá! Preciso de suporte técnico no site Inteligência Previdenciária & Auditoria."})
whats_suporte = f"https://wa.me/{WHATSAPP_NUMERO}?{params_sup}"

st.markdown(f"""
<div class="floating-container">
    <a href="?abrir_ia=1" target="_self" class="float-btn float-gemini">
        <span>✦ Dúvidas INSS • Gemini</span>
    </a>
    <a href="{whats_suporte}" target="_blank" rel="noopener noreferrer" class="float-btn float-support">
        <span>💬 WhatsApp Suporte</span>
    </a>
</div>
""", unsafe_allow_html=True)
