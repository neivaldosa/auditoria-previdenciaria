import re
from fpdf import FPDF


def _sanitizar_texto(texto) -> str:
    if texto is None:
        return ""
    s = str(texto)
    s = s.replace("\u2014", " - ").replace("\u2013", " - ")
    s = s.replace("\u201c", '"').replace("\u201d", '"')
    s = s.replace("\u2018", "'").replace("\u2019", "'")
    s = s.replace("\u2026", "...")
    s = s.replace("\u2248", "~")
    s = s.replace("\u00a0", " ")
    s = re.sub(r"[^\x00-\xff]", "", s)
    return s


def _limpar_rotulo_aba(nome_aba: str) -> str:
    limpo = _sanitizar_texto(nome_aba)
    limpo = re.sub(r"^\d+\.\s*", "", limpo)
    limpo = re.sub(r"^[^\w]+", "", limpo).strip()
    return limpo


def _quebrar_tokens_longos(texto: str, max_len: int = 34) -> str:
    partes = []
    for palavra in str(texto).split(" "):
        if len(palavra) > max_len:
            pedacos = [palavra[i:i + max_len] for i in range(0, len(palavra), max_len)]
            partes.append(" ".join(pedacos))
        else:
            partes.append(palavra)
    return " ".join(partes)


def _simular_linhas_celula(pdf: FPDF, texto: str, largura_col: float, tamanho_fonte: float, bold: bool = False) -> list[str]:
    limpo = _quebrar_tokens_longos(_sanitizar_texto(texto), max_len=34)
    if not limpo:
        return [""]
    efetiva = max(largura_col - 2.6, 8.0)
    pdf.set_font("Helvetica", "B" if bold else "", tamanho_fonte)

    linhas_finais: list[str] = []
    for paragrafo in limpo.split("\n"):
        palavras = paragrafo.split(" ")
        atual = ""
        for pal in palavras:
            candidata = pal if not atual else f"{atual} {pal}"
            if pdf.get_string_width(candidata) <= efetiva:
                atual = candidata
            else:
                if atual:
                    linhas_finais.append(atual)
                if pdf.get_string_width(pal) <= efetiva:
                    atual = pal
                else:
                    ped = ""
                    for ch in pal:
                        cand_ch = ped + ch
                        if pdf.get_string_width(cand_ch) <= efetiva:
                            ped = cand_ch
                        else:
                            if ped:
                                linhas_finais.append(ped)
                            ped = ch
                    atual = ped
        linhas_finais.append(atual)
    return linhas_finais if linhas_finais else [""]


class _PDFExecutivo(FPDF):
    def __init__(self):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.set_margins(left=12, top=12, right=12)
        self.set_auto_page_break(auto=True, margin=14)

    def header(self):
        self.set_fill_color(15, 41, 58)
        self.rect(0, 0, 210, 28, style="F")
        self.set_fill_color(197, 155, 39)
        self.rect(0, 28, 210, 1.2, style="F")

        self.set_xy(12, 6)
        self.set_font("Helvetica", "B", 13.5)
        self.set_text_color(255, 255, 255)
        self.cell(0, 6.5, _sanitizar_texto("INTELIGENCIA PREVIDENCIARIA & AUDITORIA"), ln=1)

        self.set_xy(12, 13.5)
        self.set_font("Helvetica", "B", 8)
        self.set_text_color(243, 208, 107)
        self.cell(
            0,
            5,
            _sanitizar_texto("DOSSIE TECNICO DE CNIS, ENQUADRAMENTO PCD (LC 142) E PROJECAO DE RENDA"),
            ln=1,
        )

        self.set_xy(12, 19.5)
        self.set_font("Helvetica", "", 7.5)
        self.set_text_color(215, 224, 232)
        self.cell(
            0,
            4.5,
            _sanitizar_texto("WhatsApp: +55 21 96880-7955  |  E-mail: inteligenciaprevidenciariaaudi@gmail.com"),
            ln=1,
        )
        self.set_y(33)

    def footer(self):
        self.set_y(-11)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(100, 116, 139)
        self.cell(
            0,
            6,
            _sanitizar_texto(
                f"Inteligencia Previdenciaria & Auditoria - Relatorio Tecnico em Memoria (LGPD) | Pagina {self.page_no()}"
            ),
            align="C",
        )


def _desenhar_linha_tabela(
    pdf: FPDF,
    valores: list[str],
    larguras: list[float],
    alinhamentos: list[str],
    negritos: list[bool],
    cor_fundo: tuple[int, int, int] | None,
    cor_texto: tuple[int, int, int] = (30, 41, 59),
    tamanho_fonte: float = 8.0,
    alt_linha: float = 4.5,
):
    linhas_por_col = [
        _simular_linhas_celula(pdf, v, w, tamanho_fonte, bold=b)
        for v, w, b in zip(valores, larguras, negritos)
    ]
    max_linhas = max((len(lns) for lns in linhas_por_col), default=1)
    h_row = max(max_linhas * alt_linha + 2.6, alt_linha + 2.8)

    if pdf.get_y() + h_row > pdf.h - pdf.b_margin:
        pdf.add_page()

    x_ini = pdf.l_margin
    y_ini = pdf.get_y()

    for idx, (lns_col, w, align, bold) in enumerate(zip(linhas_por_col, larguras, alinhamentos, negritos)):
        x_cel = x_ini + sum(larguras[:idx])
        if cor_fundo is not None:
            pdf.set_fill_color(*cor_fundo)
            pdf.rect(x_cel, y_ini, w, h_row, style="F")
        pdf.set_draw_color(215, 222, 232)
        pdf.rect(x_cel, y_ini, w, h_row, style="D")

        pdf.set_font("Helvetica", "B" if bold else "", tamanho_fonte)
        pdf.set_text_color(*cor_texto)
        for i_l, ln_txt in enumerate(lns_col):
            y_l = y_ini + 1.3 + (i_l * alt_linha)
            pdf.set_xy(x_cel + 1.3, y_l)
            pdf.cell(max(w - 2.6, 6.0), alt_linha, ln_txt, align=align)

    pdf.set_xy(x_ini, y_ini + h_row)


def _secao_titulo(pdf: FPDF, titulo: str):
    if pdf.get_y() + 14 > pdf.h - pdf.b_margin:
        pdf.add_page()
    pdf.ln(3.0)
    pdf.set_x(pdf.l_margin)
    pdf.set_font("Helvetica", "B", 10.5)
    pdf.set_text_color(15, 41, 58)
    pdf.cell(0, 6, _sanitizar_texto(titulo), ln=1)
    y_linha = pdf.get_y()
    pdf.set_draw_color(197, 155, 39)
    pdf.set_line_width(0.45)
    pdf.line(pdf.l_margin, y_linha, pdf.w - pdf.r_margin, y_linha)
    pdf.set_line_width(0.2)
    pdf.ln(2.5)


def criar_pdf_executivo(caminho_saida: str, df_res, df_fin, parecer_texto: str, abas_completas: dict | None = None):
    pdf = _PDFExecutivo()
    pdf.add_page()
    largura_util = pdf.w - pdf.l_margin - pdf.r_margin

    _secao_titulo(pdf, "1. RESUMO EXECUTIVO DO SEGURADO")
    if df_res is not None and not df_res.empty:
        col_ind = df_res.columns[0]
        col_val = df_res.columns[1] if len(df_res.columns) > 1 else df_res.columns[0]
        w_esq = largura_util * 0.34
        w_dir = largura_util * 0.66
        for idx_r, (_, row) in enumerate(df_res.iterrows()):
            ind_txt = str(row.get(col_ind, ""))
            val_txt = str(row.get(col_val, ""))
            eh_sim = ind_txt.strip().startswith("Simulação") or ind_txt.strip().startswith("Simulacao")
            eh_sep = "---" in ind_txt
            if eh_sep:
                fundo = (226, 232, 240)
                cor_t = (15, 41, 58)
                bold_dir = True
            elif eh_sim:
                fundo = (254, 242, 242)
                cor_t = (153, 27, 27)
                bold_dir = True
            else:
                fundo = (248, 250, 252) if idx_r % 2 == 0 else (255, 255, 255)
                cor_t = (15, 41, 58) if "TEMPO LÍQUIDO" in ind_txt.upper() or "TEMPO LIQUIDO" in ind_txt.upper() else (30, 41, 59)
                bold_dir = "TEMPO LÍQUIDO" in ind_txt.upper() or "TEMPO LIQUIDO" in ind_txt.upper()

            _desenhar_linha_tabela(
                pdf,
                [ind_txt, val_txt],
                [w_esq, w_dir],
                ["L", "L"],
                [True, bold_dir],
                fundo,
                cor_texto=cor_t,
                tamanho_fonte=7.8,
                alt_linha=4.4,
            )

    _secao_titulo(pdf, "2. PROJECAO FINANCEIRA E COMPARATIVO DE REGRAS (BASE 2026)")
    if df_fin is not None and not df_fin.empty:
        c_met = df_fin.columns[0]
        c_val = df_fin.columns[1] if len(df_fin.columns) > 1 else df_fin.columns[0]
        w_esq = largura_util * 0.40
        w_dir = largura_util * 0.60
        for idx_f, (_, row) in enumerate(df_fin.iterrows()):
            met_txt = str(row.get(c_met, ""))
            val_txt = str(row.get(c_val, ""))
            destaque_verde = "Diferença Mensal" in met_txt or "Diferenca Mensal" in met_txt
            fundo = (240, 253, 244) if destaque_verde else ((248, 250, 252) if idx_f % 2 == 0 else (255, 255, 255))
            cor_t = (21, 128, 61) if destaque_verde else (30, 41, 59)
            _desenhar_linha_tabela(
                pdf,
                [met_txt, val_txt],
                [w_esq, w_dir],
                ["L", "L"],
                [True, destaque_verde or "Estimativa" in met_txt],
                fundo,
                cor_texto=cor_t,
                tamanho_fonte=8.0,
                alt_linha=4.5,
            )

    if parecer_texto:
        _secao_titulo(pdf, "3. PARECER TECNICO E PLANO DE ACAO NO INSS")
        for linha_raw in str(parecer_texto).splitlines():
            if not linha_raw.strip():
                pdf.ln(1.5)
                continue
            eh_destaque_pend = any(k in linha_raw.upper() for k in ["ERRO CRÍTICO", "ERRO CRITICO", "PENDÊNCIA", "PENDENCIA", "AÇÃO:", "ACAO:", "FALTAM", "SEM DATA"])
            lns_p = _simular_linhas_celula(pdf, linha_raw, largura_util, 8.0, bold=eh_destaque_pend)
            h_p = len(lns_p) * 4.5 + 1.2
            if pdf.get_y() + h_p > pdf.h - pdf.b_margin:
                pdf.add_page()
            y_p = pdf.get_y()
            if eh_destaque_pend:
                pdf.set_fill_color(254, 242, 242)
                pdf.rect(pdf.l_margin, y_p, largura_util, h_p, style="F")
                pdf.set_text_color(153, 27, 27)
                pdf.set_font("Helvetica", "B", 8.0)
            else:
                pdf.set_text_color(30, 41, 59)
                pdf.set_font("Helvetica", "", 8.0)
            for i_lp, lp in enumerate(lns_p):
                pdf.set_xy(pdf.l_margin + 1.0, y_p + 0.6 + i_lp * 4.5)
                pdf.cell(largura_util - 2.0, 4.5, lp)
            pdf.set_xy(pdf.l_margin, y_p + h_p)

    if abas_completas:
        for nome_aba, df_aba in abas_completas.items():
            if df_aba is None or df_aba.empty:
                continue
            titulo_limpo = _limpar_rotulo_aba(nome_aba)
            if titulo_limpo.upper() in {"TEMPO LIQUIDO", "VALOR ESTIMADO (RMI)", "PARECER FINAL"}:
                continue

            _secao_titulo(pdf, f"DETALHAMENTO - {titulo_limpo.upper()}")
            cols = [str(c) for c in df_aba.columns]
            n_cols = len(cols)
            if n_cols == 0:
                continue

            larguras_col = [largura_util / n_cols] * n_cols
            _desenhar_linha_tabela(
                pdf,
                cols,
                larguras_col,
                ["L"] * n_cols,
                [True] * n_cols,
                (15, 41, 58),
                cor_texto=(255, 255, 255),
                tamanho_fonte=7.2,
                alt_linha=4.1,
            )

            for idx_row, (_, r_data) in enumerate(df_aba.iterrows()):
                vals_row = [str(r_data.get(c, "")) for c in df_aba.columns]
                linha_alerta = any(
                    any(tag in v.upper() for tag in ["ERRO", "ALERTA", "ATENCAO", "PENDENCIA", "SEM DATA"])
                    for v in vals_row
                )
                fundo_r = (254, 242, 242) if linha_alerta else ((248, 250, 252) if idx_row % 2 == 0 else (255, 255, 255))
                cor_r = (153, 27, 27) if linha_alerta else (30, 41, 59)
                _desenhar_linha_tabela(
                    pdf,
                    vals_row,
                    larguras_col,
                    ["L"] * n_cols,
                    [False] * n_cols,
                    fundo_r,
                    cor_texto=cor_r,
                    tamanho_fonte=7.0,
                    alt_linha=4.0,
                )

    pdf.output(caminho_saida)
