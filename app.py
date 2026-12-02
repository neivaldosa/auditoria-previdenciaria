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
from auth_supabase import (
    renderizar_painel_acesso,
    gerar_link_checkout_personalizado,
    registrar_uso_credito_avulso,
    enviar_email_recuperacao,
    verificar_codigo_otp_recuperacao,
    atualizar_nova_senha,
    get_supabase,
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
        .mobile-only-block {
            display: none !important;
        }
    }
    @media (max-width: 768px) {
        .desktop-only-block {
            display: none !important;
        }
    }

    #MainMenu {visibility: hidden;}
    [data-testid="stToolbar"] {display: none !important;}
    [data-testid="stDecoration"] {display: none !important;}
    [data-testid="stStatusWidget"] {display: none !important;}
    [class^="viewerBadge_"] {display: none !important;}
    div[class*="StatusWidget"] {display: none !important;}

    footer {visibility: hidden;}
    header {visibility: hidden;}

    div[data-testid="stColumn"]:nth-of-type(3) a[data-testid="stBaseLinkButton-secondary"] {
        background-color: #25D366 !important;
        color: #FFFFFF !important;
        border: 1px solid #1EBE5D !important;
        font-weight: 700 !important;
    }
    div[data-testid="stColumn"]:nth-of-type(3) a[data-testid="stBaseLinkButton-secondary"]:hover {
        background-color: #1EBE5D !important;
    }

    .block-container {
        padding-top: 1.1rem !important;
        padding-bottom: 2.5rem !important;
        max-width: 96% !important;
    }

    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0F293A 0%, #16364D 100%) !important;
        border-right: 2px solid #C59B27 !important;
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
            padding-bottom: 6.5rem !important;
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
