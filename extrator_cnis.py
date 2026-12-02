import io
import re
from datetime import datetime, timedelta
import pandas as pd
import pdfplumber
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TETOS_INSS = {
    1994: 582.86, 1995: 832.66, 1996: 957.56, 1997: 1031.87, 1998: 1081.50,
    1999: 1255.32, 2000: 1328.25, 2001: 1430.00, 2002: 1561.56, 2003: 1869.34,
    2004: 2508.72, 2005: 2668.15, 2006: 2801.82, 2007: 2894.28, 2008: 3038.99,
    2009: 3218.90, 2010: 3467.40, 2011: 3691.74, 2012: 3916.20, 2013: 4159.00,
    2014: 4390.24, 2015: 4663.75, 2016: 5189.82, 2017: 5531.31, 2018: 5645.80,
    2019: 5839.45, 2020: 6101.06, 2021: 6433.57, 2022: 7087.22, 2023: 7507.49,
    2024: 7786.02, 2025: 8157.41, 2026: 8475.55
}

FATOR_ATUALIZACAO_APROX = {
    1994: 7.45, 1995: 6.10, 1996: 5.25, 1997: 4.90, 1998: 4.70, 1999: 4.45,
    2000: 4.15, 2001: 3.85, 2002: 3.50, 2003: 3.05, 2004: 2.85, 2005: 2.68,
    2006: 2.58, 2007: 2.48, 2008: 2.34, 2009: 2.22, 2010: 2.10, 2011: 1.97,
    2012: 1.86, 2013: 1.76, 2014: 1.66, 2015: 1.52,
    2016: 1.38, 2017: 1.33, 2018: 1.29, 2019: 1.24, 2020: 1.18, 2021: 1.09,
    2022: 1.01, 2023: 1.00, 2024: 1.00, 2025: 1.00, 2026: 1.00
}


def _fmt_brl(valor: float) -> str:
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def calcular_tempo_liquido(vinculos):
    intervalos = []
    for v in vinculos:
        if v["Data_Admissao"]:
            dt_ini = datetime.strptime(v["Data_Admissao"], "%d/%m/%Y")
            if v["Data_Demissao"]:
                dt_fim = datetime.strptime(v["Data_Demissao"], "%d/%m/%Y")
            elif v["Ultima_Remun"]:
                mes, ano = map(int, v["Ultima_Remun"].split("/"))
                dt_fim = datetime(ano, mes, 28)
            else:
                continue
            if dt_fim >= dt_ini:
                intervalos.append((dt_ini, dt_fim))

    if not intervalos:
        return 0

    intervalos.sort()
    unificados = [intervalos.pop(0)]

    for atual_ini, atual_fim in intervalos:
        ult_ini, ult_fim = unificados[-1]
        if atual_ini <= ult_fim + timedelta(days=1):
            unificados[-1] = (ult_ini, max(ult_fim, atual_fim))
        else:
            unificados.append((atual_ini, atual_fim))

    return sum((fim - ini).days + 1 for ini, fim in unificados)


def formatar_ymd(dias_totais):
    anos = int(dias_totais // 365.25)
    resto_ano = dias_totais % 365.25
    meses = int(resto_ano // 30.4375)
    dias = int(round(resto_ano % 30.4375))
    return f"{anos} anos, {meses} meses e {dias} dias"


def formatar_ymd_curto(dias_totais):
    anos = int(dias_totais // 365.25)
    resto_ano = dias_totais % 365.25
    meses = int(resto_ano // 30.4375)
    dias = int(round(resto_ano % 30.4375))
    return f"{anos}a {meses}m {dias}d"


def _tabela_pontos_homem(ano: int) -> int:
    return min(105, max(103, 103 + (ano - 2026)))


def _tabela_pontos_mulher(ano: int) -> int:
    return min(100, max(93, 93 + (ano - 2026)))


def _idade_progressiva_homem_meses(ano: int) -> int:
    return 774 if ano <= 2026 else 780


def _idade_progressiva_mulher_meses(ano: int) -> int:
    return 714 if ano <= 2026 else 720


def calcular_blocos_aposentadoria(
    sexo: str,
    dt_nasc: datetime | None,
    dias_liquidos: int,
    media_100: float,
    media_80_maiores: float,
    piso_2026: float,
    teto_2026: float,
    vinculos: list[dict],
    ambiente_operacional: bool = False,
    total_dias_bonus_especial: int = 0,
    possui_pcd: bool = True,
    dt_primeira_contrib: datetime | None = None,
):
    hoje = datetime.now()
    ano_atual = hoje.year
    anos_contrib = dias_liquidos / 365.25
    idade_anos = ((hoje - dt_nasc).days / 365.25) if dt_nasc else None
    idade_meses = int(round(idade_anos * 12)) if idade_anos is not None else None

    sexo_norm = (sexo or "M").strip().upper()
    dt_reforma_corte = datetime(2019, 11, 13)
    filiado_apos_reforma = bool(dt_primeira_contrib and dt_primeira_contrib > dt_reforma_corte)

    base_tempo_exigido = 35.0 if sexo_norm == "M" else 30.0
    if sexo_norm == "M":
        idade_min_idade = 65.0
        carencia_min_anos = 20.0 if filiado_apos_reforma else 15.0
        base_coef = 20
    else:
        idade_min_idade = 62.0
        carencia_min_anos = 15.0
        base_coef = 15

    def _rmi_com_anos(anos_proj: float, usar_80: bool = False):
        base_media = media_80_maiores if (usar_80 and media_80_maiores > 0) else media_100
        if base_media <= 0:
            return 0.0, 0.0
        coef = min(1.0, 0.60 + 0.02 * max(0.0, anos_proj - base_coef))
        rmi = max(piso_2026, min(teto_2026, base_media * coef))
        return coef, rmi

    blocos = []

    # 1. Regra dos Pontos (Transição)
    pend_pontos = []
    if idade_anos is None:
        pend_pontos.append("Data de nascimento não localizada no CNIS")
    if anos_contrib < base_tempo_exigido:
        pend_pontos.append(
            f"Faltam {(base_tempo_exigido - anos_contrib):.1f} anos de contribuição para o mínimo de {int(base_tempo_exigido)} anos"
        )

    anos_para_pontos = None
    meta_atingida = _tabela_pontos_homem(ano_atual) if sexo_norm == "M" else _tabela_pontos_mulher(ano_atual)
    pontos_atuais = (idade_anos + anos_contrib) if idade_anos is not None else 0.0
    if idade_anos is not None:
        for passo in range(0, 46):
            ano_proj = ano_atual + passo
            id_proj = idade_anos + passo
            tc_proj = anos_contrib + passo
            meta_pts = _tabela_pontos_homem(ano_proj) if sexo_norm == "M" else _tabela_pontos_mulher(ano_proj)
            if tc_proj >= base_tempo_exigido and (id_proj + tc_proj) >= meta_pts:
                anos_para_pontos = float(passo)
                meta_atingida = meta_pts
                break
        else:
            pend_pontos.append(f"Não atinge a pontuação de transição (meta {meta_atingida} pts) no horizonte projetado")

        if anos_para_pontos and anos_para_pontos > 0:
            pend_pontos.append(
                f"Faltam {anos_para_pontos:.1f} anos de trabalho contínuo para somar {meta_atingida} pontos"
            )

    coef_p, rmi_p = _rmi_com_anos(anos_contrib + (anos_para_pontos or 0.0), usar_80=False)
    obs_pontos = (
        f"Exige no mínimo {int(base_tempo_exigido)} anos de contribuição e {meta_atingida} pontos (idade + tempo). "
        f"Hoje soma {pontos_atuais:.2f} pontos; faltam {max(0.0, base_tempo_exigido - anos_contrib):.1f} anos de contribuição "
        f"e ~{(anos_para_pontos or 0.0):.1f} anos contínuos para alcançar os {meta_atingida} pontos."
        if idade_anos is not None
        else "Data de nascimento não localizada no CNIS para cálculo exato dos pontos."
    )
    blocos.append({
        "modalidade": "Regra dos Pontos (Transição)",
        "base_legal": "Art. 15 da Emenda Constitucional nº 103/2019 (Reforma da Previdência)",
        "base_legal_curta": "Art. 15 da EC nº 103/2019",
        "tempo_estimado": (
            "Direito já atingido"
            if anos_para_pontos == 0
            else (
                f"~{anos_para_pontos:.1f} anos ({hoje.year + int(round(anos_para_pontos))})"
                if anos_para_pontos is not None
                else "Verificar data de nascimento"
            )
        ),
        "estimativa_valor": f"R$ {rmi_p:,.2f} (Coef. {int(round(coef_p * 100))}%)" if rmi_p > 0 else "Sem base salarial no CNIS",
        "estimativa_valor_brl": f"{_fmt_brl(rmi_p)} (Coef. {int(round(coef_p * 100))}%)" if rmi_p > 0 else "Sem base salarial no CNIS",
        "pendencias_vermelho": pend_pontos if pend_pontos else ["Requisitos cumpridos"],
        "observacao_detalhada": obs_pontos,
    })

    # 2. Idade Mínima Progressiva (Transição)
    pend_prog = []
    if anos_contrib < base_tempo_exigido:
        pend_prog.append(
            f"Faltam {(base_tempo_exigido - anos_contrib):.1f} anos de contribuição para atingir {int(base_tempo_exigido)} anos"
        )

    anos_para_prog = None
    meta_idade_str = "65a0m" if sexo_norm == "M" else "60a0m"
    if idade_meses is not None:
        for passo_meses in range(0, 480):
            ano_proj = ano_atual + ((hoje.month - 1 + passo_meses) // 12)
            id_proj_meses = idade_meses + passo_meses
            tc_proj_anos = anos_contrib + (passo_meses / 12.0)
            meta_m = (
                _idade_progressiva_homem_meses(ano_proj)
                if sexo_norm == "M"
                else _idade_progressiva_mulher_meses(ano_proj)
            )
            if id_proj_meses >= meta_m and tc_proj_anos >= base_tempo_exigido:
                anos_para_prog = passo_meses / 12.0
                meta_idade_str = f"{meta_m // 12}a{meta_m % 12}m"
                break
        else:
            pend_prog.append(f"Não atinge {meta_idade_str} + {int(base_tempo_exigido)} anos no horizonte projetado")

        if anos_para_prog and anos_para_prog > 0:
            pend_prog.append(
                f"Faltam {anos_para_prog:.1f} anos para cumprir idade progressiva ({meta_idade_str}) e tempo mínimo"
            )
    else:
        pend_prog.append("Data de nascimento não localizada no CNIS")

    coef_pr, rmi_pr = _rmi_com_anos(anos_contrib + (anos_para_prog or 0.0), usar_80=False)
    idade_alvo_prog = 65 if sexo_norm == "M" else 62
    obs_prog = (
        f"Exige {idade_alvo_prog} anos de idade (teto da tabela progressiva a partir de 2027) e {int(base_tempo_exigido)} anos de contribuição. "
        f"Hoje faltam {max(0.0, base_tempo_exigido - anos_contrib):.1f} anos de contribuição e ~{(anos_para_prog or 0.0):.1f} anos para atingir a idade mínima de {idade_alvo_prog} anos."
        if idade_meses is not None
        else "Data de nascimento não localizada no CNIS."
    )
    blocos.append({
        "modalidade": "Idade Mínima Progressiva (Transição)",
        "base_legal": "Art. 16 da EC nº 103/2019 e art. 188-J do Decreto nº 3.048/1999",
        "base_legal_curta": "Art. 16 da EC nº 103/2019",
        "tempo_estimado": (
            "Direito já atingido"
            if anos_para_prog == 0
            else (
                f"~{anos_para_prog:.1f} anos ({hoje.year + int(round(anos_para_prog))})"
                if anos_para_prog is not None
                else "Verificar data de nascimento"
            )
        ),
        "estimativa_valor": f"R$ {rmi_pr:,.2f} (Coef. {int(round(coef_pr * 100))}%)" if rmi_pr > 0 else "Sem base salarial no CNIS",
        "estimativa_valor_brl": f"{_fmt_brl(rmi_pr)} (Coef. {int(round(coef_pr * 100))}%)" if rmi_pr > 0 else "Sem base salarial no CNIS",
        "pendencias_vermelho": pend_prog if pend_prog else ["Requisitos cumpridos"],
        "observacao_detalhada": obs_prog,
    })

    # 3. Aposentadoria Programada / Por Idade
    pend_idade = []
    anos_para_idade = None
    if idade_anos is not None:
        if idade_anos < idade_min_idade:
            anos_para_idade = idade_min_idade - idade_anos
            pend_idade.append(
                f"Faltam {anos_para_idade:.1f} anos para atingir a idade mínima de {int(idade_min_idade)} anos"
            )
        else:
            anos_para_idade = 0.0
    else:
        pend_idade.append("Data de nascimento não localizada no CNIS")

    if anos_contrib < carencia_min_anos:
        falta_car = carencia_min_anos - anos_contrib
        detalhe_novo_filiado = (
            " (novo filiado após 13/11/2019)"
            if (sexo_norm == "M" and filiado_apos_reforma)
            else ""
        )
        pend_idade.append(
            f"Faltam {falta_car:.1f} anos de contribuição para o mínimo de {int(carencia_min_anos)} anos{detalhe_novo_filiado}"
        )
        if anos_para_idade is not None:
            anos_para_idade = max(anos_para_idade, falta_car)

    coef_id, rmi_id = _rmi_com_anos(anos_contrib + (anos_para_idade or 0.0), usar_80=False)
    status_car = (
        f"requisito de tempo já cumprido com {formatar_ymd_curto(dias_liquidos)}"
        if anos_contrib >= carencia_min_anos
        else f"faltam {max(0.0, carencia_min_anos - anos_contrib):.1f} anos de contribuição"
    )
    obs_idade = (
        f"Exige {int(idade_min_idade)} anos de idade e no mínimo {int(carencia_min_anos)} anos de contribuição ({status_car}). "
        f"Hoje faltam ~{(anos_para_idade or 0.0):.1f} anos para atingir a idade mínima de {int(idade_min_idade)} anos."
        if idade_anos is not None
        else "Data de nascimento não localizada no CNIS."
    )
    blocos.append({
        "modalidade": "Aposentadoria Programada / Por Idade",
        "base_legal": "Art. 19 da EC nº 103/2019 e art. 48 da Lei nº 8.213/1991",
        "base_legal_curta": "Art. 19 da EC 103/19 e Lei 8.213/91",
        "tempo_estimado": (
            "Direito já atingido"
            if anos_para_idade == 0
            else (
                f"~{anos_para_idade:.1f} anos ({hoje.year + int(round(anos_para_idade))})"
                if anos_para_idade is not None
                else "Verificar data de nascimento"
            )
        ),
        "estimativa_valor": f"R$ {rmi_id:,.2f} (Coef. {int(round(coef_id * 100))}%)" if rmi_id > 0 else "Sem base salarial no CNIS",
        "estimativa_valor_brl": f"{_fmt_brl(rmi_id)} (Coef. {int(round(coef_id * 100))}%)" if rmi_id > 0 else "Sem base salarial no CNIS",
        "pendencias_vermelho": pend_idade if pend_idade else ["Requisitos cumpridos"],
        "observacao_detalhada": obs_idade,
    })

    # 4. Regra PCD (LC 142/2013 - Sempre exibida como comparativo de referência e para nivelar com TEMPO LÍQUIDO)
    meta_pcd_leve = 33.0 if sexo_norm == "M" else 28.0
    meta_pcd_mod = 29.0 if sexo_norm == "M" else 24.0
    meta_pcd_grave = 25.0 if sexo_norm == "M" else 20.0
    falta_pcd = max(0.0, meta_pcd_leve - anos_contrib)
    falta_mod = max(0.0, meta_pcd_mod - anos_contrib)
    falta_grave = max(0.0, meta_pcd_grave - anos_contrib)
    rmi_pcd_val = max(piso_2026, min(teto_2026, media_80_maiores)) if media_80_maiores > 0 else 0.0
    pend_pcd = []
    if not possui_pcd:
        pend_pcd.append("Simulação referencial (perfil PCD não marcado na barra lateral)")
    if falta_pcd > 0:
        pend_pcd.append(
            f"Faltam {falta_pcd:.1f} anos para Grau Leve ({int(meta_pcd_leve)}a) — ou menos se Grau Moderado/Grave (ver aba PCD)"
        )
    pend_pcd.append("Requer laudo médico e avaliação biopsicossocial do INSS (LC 142/2013)")
    prefixo_status_pcd = "" if possui_pcd else "[Simulação referencial] "
    obs_pcd = (
        f"{prefixo_status_pcd}Não exige idade mínima (aplica fator previdenciário apenas se benéfico). "
        f"Faltam ~{falta_pcd:.1f} anos para Grau Leve ({int(meta_pcd_leve)}a), ~{falta_mod:.1f} anos para Grau Moderado ({int(meta_pcd_mod)}a) "
        f"ou ~{falta_grave:.1f} anos para Grau Grave ({int(meta_pcd_grave)}a) — requer laudo médico e avaliação biopsicossocial."
    )
    blocos.append({
        "modalidade": "Aposentadoria PCD (LC 142/2013)",
        "base_legal": "Art. 3º da Lei Complementar nº 142/2013 e art. 70-B do Decreto nº 3.048/1999",
        "base_legal_curta": "Art. 3º da LC nº 142/2013",
        "tempo_estimado": (
            "Direito já atingido (Grau Leve)"
            if falta_pcd == 0
            else f"~{falta_pcd:.1f} anos ({hoje.year + int(round(falta_pcd))})"
        ),
        "estimativa_valor": f"R$ {rmi_pcd_val:,.2f} (100% da média 80% maiores)" if rmi_pcd_val > 0 else "Sem base salarial no CNIS",
        "estimativa_valor_brl": f"{_fmt_brl(rmi_pcd_val)} (100% 80% maiores)" if rmi_pcd_val > 0 else "Sem base salarial no CNIS",
        "pendencias_vermelho": pend_pcd,
        "observacao_detalhada": obs_pcd,
    })

    # 5. Conversão Especial / PPP (quando aplicável)
    if ambiente_operacional and total_dias_bonus_especial > 0:
        anos_com_bonus = (dias_liquidos + total_dias_bonus_especial) / 365.25
        falta_esp_base = max(0.0, base_tempo_exigido - anos_com_bonus)
        coef_esp, rmi_esp = _rmi_com_anos(anos_com_bonus + falta_esp_base, usar_80=False)
        pend_esp = [
            f"Bônus estimado de {formatar_ymd(total_dias_bonus_especial)} até 13/11/2019 (requer PPP/LTCAT)"
        ]
        if falta_esp_base > 0:
            pend_esp.append(f"Faltam {falta_esp_base:.1f} anos já considerando o acréscimo especial")
        obs_esp = (
            f"Com acréscimo de {formatar_ymd(total_dias_bonus_especial)} (fator {1.4 if sexo_norm == 'M' else 1.2} até 13/11/2019), "
            f"faltam ~{falta_esp_base:.1f} anos para completar {int(base_tempo_exigido)} anos de contribuição mediante apresentação de PPP/LTCAT."
        )
        blocos.append({
            "modalidade": "Tempo Comum + Conversão Especial (PPP)",
            "base_legal": "Art. 57 da Lei nº 8.213/1991 e art. 25, § 2º da EC nº 103/2019",
            "base_legal_curta": "Art. 57 da Lei 8.213/91",
            "tempo_estimado": (
                "Tempo mínimo atingido com PPP"
                if falta_esp_base == 0
                else f"~{falta_esp_base:.1f} anos ({hoje.year + int(round(falta_esp_base))})"
            ),
            "estimativa_valor": f"R$ {rmi_esp:,.2f} (Coef. {int(round(coef_esp * 100))}%)" if rmi_esp > 0 else "Sem base salarial no CNIS",
            "estimativa_valor_brl": f"{_fmt_brl(rmi_esp)} (Coef. {int(round(coef_esp * 100))}%)" if rmi_esp > 0 else "Sem base salarial no CNIS",
            "pendencias_vermelho": pend_esp,
            "observacao_detalhada": obs_esp,
        })

    linhas_txt = []
    for b in blocos:
        pend_str = " | ".join(b["pendencias_vermelho"])
        linhas_txt.append(
            f"• {b['modalidade']}: Tempo: {b['tempo_estimado']} | "
            f"Valor: {b['estimativa_valor']} | Pendências: {pend_str}"
        )
    return blocos, "\n".join(linhas_txt)


def extrair_cnis_v5(fonte_pdf, destino_excel, sexo="M", ambiente_operacional=False, possui_pcd=True):
    """
    fonte_pdf: caminho (str) ou objeto io.BytesIO contendo o PDF do CNIS.
    destino_excel: caminho (str) ou objeto io.BytesIO onde o Excel será gravado.
    """
    vinculos = []
    remuneracoes_dict = {}
    vinculo_atual = None
    data_nascimento = ""
    nome_segurado = ""

    with pdfplumber.open(fonte_pdf) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text(layout=True)
            if not texto:
                continue

            for linha in texto.split("\n"):
                linha_limpa = " ".join(linha.split())
                if not linha_limpa:
                    continue

                if "Nome:" in linha_limpa and not nome_segurado:
                    m_nome = re.search(r"Nome:\s*(.+?)(?:Data|$)", linha_limpa)
                    if m_nome:
                        nome_segurado = m_nome.group(1).strip()

                if "Data de nascimento:" in linha_limpa and not data_nascimento:
                    m_nasc = re.search(r"Data de nascimento:\s*(\d{2}/\d{2}/\d{4})", linha_limpa)
                    if m_nasc:
                        data_nascimento = m_nasc.group(1)

                for m_rem in re.finditer(r"\b(\d{2}/\d{4})\s+([\d\.]+,\d{2})\b", linha_limpa):
                    comp = m_rem.group(1)
                    val_str = m_rem.group(2).replace(".", "").replace(",", ".")
                    try:
                        val_float = float(val_str)
                        mes_c, ano_c = map(int, comp.split("/"))
                        if ano_c > 1994 or (ano_c == 1994 and mes_c >= 7):
                            remuneracoes_dict[comp] = remuneracoes_dict.get(comp, 0.0) + val_float
                    except ValueError:
                        pass

                match_inicio = re.match(r"^(\d{1,2})\s+(\d{3}\.\d{5}\.\d{2}-\d)\s+(.+)$", linha_limpa)
                if match_inicio:
                    seq = int(match_inicio.group(1))
                    resto = match_inicio.group(3)

                    if "Benefício" in resto or "AUXÍLIO" in resto or "AUXILIO" in resto:
                        vinculo_atual = None
                        continue

                    if vinculo_atual:
                        vinculos.append(vinculo_atual)

                    match_cnpj = re.search(r"(\d{2}\.\d{3}\.\d{3}(?:/\d{4}-\d{2})?)", resto)
                    if match_cnpj:
                        cnpj = match_cnpj.group(1)
                    elif "RECOLHIMENTO" in resto or "Contribuinte Individual" in resto or "Facultativo" in resto:
                        cnpj = "RECOLHIMENTO (NIT)"
                    else:
                        cnpj = "Não informado"

                    datas = re.findall(r"\b\d{2}/\d{2}/\d{4}\b", resto)
                    data_ini = datas.pop(0) if datas else ""
                    data_fim = datas.pop(0) if datas else ""

                    competencias_linha = re.findall(r"\b\d{2}/\d{4}\b", resto)
                    ult_remun = competencias_linha.pop() if competencias_linha else ""

                    if "Empregado ou Agente" in resto:
                        tipo_encontrado = "Empregado ou Agente Público"
                    elif "Contribuinte Individual" in resto:
                        tipo_encontrado = "Contribuinte Individual"
                    elif "Facultativo" in resto:
                        tipo_encontrado = "Facultativo"
                    elif "Segurado Especial" in resto:
                        tipo_encontrado = "Segurado Especial"
                    else:
                        tipo_encontrado = "Não identificado"

                    empresa = resto.replace(cnpj, "") if match_cnpj else resto
                    for corte in ["Empregado ou Agente", "Contribuinte Individual", "Facultativo", "Segurado Especial"]:
                        if corte in empresa:
                            empresa = empresa.split(corte).pop(0)
                            break

                    empresa = re.sub(r"\b[A-Z0-9]*\d{4,}[A-Z0-9]*\b", "", empresa)
                    empresa = " ".join(empresa.split()).strip(" -")

                    if not empresa and cnpj == "RECOLHIMENTO (NIT)":
                        empresa = "RECOLHIMENTO INDIVIDUAL / MEI"

                    vinculo_atual = {
                        "Seq": seq, "Nome_Empresa": empresa, "CNPJ_Codigo": cnpj,
                        "Tipo_Filiado": tipo_encontrado, "Data_Admissao": data_ini,
                        "Data_Demissao": data_fim, "Ultima_Remun": ult_remun,
                        "Indicadores_Lista": [], "Dias_Totais": 0, "Dias_Pre_Reforma_2019": 0,
                        "Potencial_Especial": "Não", "Status_Auditoria": "OK",
                        "Plano_Acao_INSS": "Nenhuma pendência identificada neste vínculo.",
                    }
                    continue

                if vinculo_atual:
                    if "Indicadores:" in linha_limpa:
                        parte_ind = linha_limpa.split("Indicadores:").pop()
                        for ind in parte_ind.split(","):
                            ind_limpo = ind.strip()
                            if ind_limpo and ind_limpo not in vinculo_atual["Indicadores_Lista"]:
                                vinculo_atual["Indicadores_Lista"].append(ind_limpo)

                    for sigla in ["IREM-ACD", "IREM-INDPEND", "IVIN-JORN-DIFERENCIADA", "PREM-BLOQ-EC103", "IREC-MEI", "IREC-LC123", "IREC-INDPEND", "PREC-FACULTCONC", "EXTEMP", "PEXT"]:
                        if sigla in linha_limpa and sigla not in vinculo_atual["Indicadores_Lista"]:
                            vinculo_atual["Indicadores_Lista"].append(sigla)

    if vinculo_atual:
        vinculos.append(vinculo_atual)

    max_seq_clt = max((x["Seq"] for x in vinculos if "Empregado" in x["Tipo_Filiado"]), default=0)
    dt_reforma = datetime(2019, 11, 13)

    for v in vinculos:
        v["Indicadores"] = ", ".join(v["Indicadores_Lista"]) if v["Indicadores_Lista"] else "Sem Pendência"
        del v["Indicadores_Lista"]

        if v["Data_Admissao"]:
            dt_ini = datetime.strptime(v["Data_Admissao"], "%d/%m/%Y")
            if v["Data_Demissao"]:
                dt_fim = datetime.strptime(v["Data_Demissao"], "%d/%m/%Y")
            elif v["Ultima_Remun"]:
                mes, ano = map(int, v["Ultima_Remun"].split("/"))
                dt_fim = datetime(ano, mes, 28)
            else:
                dt_fim = dt_ini

            v["Dias_Totais"] = max(0, (dt_fim - dt_ini).days + 1)
            if dt_ini <= dt_reforma:
                fim_pre = min(dt_fim, dt_reforma)
                v["Dias_Pre_Reforma_2019"] = (fim_pre - dt_ini).days + 1

            if not v["Data_Demissao"] and "Empregado" in v["Tipo_Filiado"]:
                if v["Seq"] < max_seq_clt:
                    v["Status_Auditoria"] = "ERRO CRÍTICO: Sem Data de Saída"
                    v["Plano_Acao_INSS"] = "Solicitar Acerto de Vínculos e Remunerações no Meu INSS e anexar baixa na CTPS ou TRCT."
                else:
                    v["Status_Auditoria"] = "VÍNCULO ATIVO (Em aberto)"
                    v["Plano_Acao_INSS"] = "Vínculo atual em curso. Contado até a última remuneração recolhida."

        palavras_risco = ["PETROLEO", "OLEO E GAS", "ENERGIA", "OFFSHORE", "QUIMICA", "MINERACAO", "METALURGICA", "HOSPITAL", "VIGILANCIA", "ELETRICA"]
        tem_risco_ramo = any(p in v["Nome_Empresa"].upper() for p in palavras_risco)

        if "PREM-BLOQ-EC103" in v["Indicadores"] or "IREC-MEI" in v["Indicadores"]:
            v["Status_Auditoria"] = "ALERTA: Recolhimento Bloqueado/Concomitante"
            v["Plano_Acao_INSS"] = "Guia MEI/Autônomo paga no mesmo mês de vínculo CLT. Não soma tempo extra."
        elif "IVIN-JORN-DIFERENCIADA" in v["Indicadores"] or tem_risco_ramo:
            if ambiente_operacional:
                v["Potencial_Especial"] = "Sim (Operacional / PPP)"
                v["Status_Auditoria"] = "OPORTUNIDADE: Atividade Especial / Risco"
                v["Plano_Acao_INSS"] = "Solicitar PPP e LTCAT à empresa e conferir código de ocorrência GFIP/eSocial."
            else:
                v["Potencial_Especial"] = "Não (Área Administrativa)"
                if v["Status_Auditoria"] == "OK":
                    v["Status_Auditoria"] = "INFO: Setor Industrial (Cargo Administrativo)"
                    v["Plano_Acao_INSS"] = "Marcação de jornada diferenciada/setor de risco, mas sem conversão especial por atuar em área administrativa."
        elif "IREM-INDPEND" in v["Indicadores"] and v["Status_Auditoria"] == "OK":
            v["Status_Auditoria"] = "ATENÇÃO: Pendência na Remuneração"
            v["Plano_Acao_INSS"] = "Guardar holerites e comprovantes de dissídio (IREM-ACD)."

    df_vinculos = pd.DataFrame(vinculos)
    dias_brutos = sum(v["Dias_Totais"] for v in vinculos)
    dias_liquidos = calcular_tempo_liquido(vinculos)
    dias_concomitantes = dias_brutos - dias_liquidos

    idade_atual = "Não informada"
    dt_nasc = None
    if data_nascimento:
        dt_nasc = datetime.strptime(data_nascimento, "%d/%m/%Y")
        idade_atual = f"{int((datetime.now() - dt_nasc).days // 365.25)} anos"

    nasc_idade_str = f"{data_nascimento} ({idade_atual})" if data_nascimento else idade_atual

    df_resumo = pd.DataFrame([
        {"Indicador": "Segurado", "Valor": nome_segurado or "Não informado"},
        {"Indicador": "Data de Nascimento / Idade Atual", "Valor": nasc_idade_str},
        {"Indicador": "Ambiente de Trabalho Informado", "Valor": "Operacional / Área de Risco" if ambiente_operacional else "Administrativo / Escritório"},
        {"Indicador": "Soma Bruta de Todos os Vínculos", "Valor": f"{dias_brutos} dias ({formatar_ymd(dias_brutos)})"},
        {
            "Indicador": "TEMPO LÍQUIDO DE CONTRIBUIÇÃO (COMUM)",
            "Valor": (
                f"{dias_liquidos} dias ({formatar_ymd(dias_liquidos)}) — já descontados {dias_concomitantes} dias concomitantes"
                if dias_concomitantes and dias_concomitantes > 0
                else f"{dias_liquidos} dias ({formatar_ymd(dias_liquidos)})"
            ),
        },
    ])

    fator_conv = 1.4 if sexo == "M" else 1.2
    linhas_especial = []
    total_dias_bonus_especial = 0

    for v in vinculos:
        if "Sim" in v["Potencial_Especial"]:
            dias_pre = v["Dias_Pre_Reforma_2019"]
            dias_bonus = int(round((dias_pre * fator_conv) - dias_pre))
            total_dias_bonus_especial += dias_bonus
            linhas_especial.append({
                "Seq": v["Seq"], "Empresa": v["Nome_Empresa"],
                "Periodo": f"{v['Data_Admissao']} a {v['Data_Demissao'] or v['Ultima_Remun']}",
                "Dias_Ate_13_11_2019": dias_pre, "Fator_Conversao": fator_conv,
                "Dias_Extras_Ganhos_Com_PPP": dias_bonus,
                "Auditoria_Recolhimento_Risco_GILRAT": "Conferir Código Ocorrência 01 a 04 na GFIP/eSocial (adicional GILRAT 6%, 9% ou 12%).",
            })

    if not linhas_especial:
        linhas_especial.append({
            "Seq": "-", "Empresa": "Nenhum período operacional com exposição a risco selecionado",
            "Periodo": "-", "Dias_Ate_13_11_2019": 0, "Fator_Conversao": fator_conv,
            "Dias_Extras_Ganhos_Com_PPP": 0,
            "Auditoria_Recolhimento_Risco_GILRAT": "Como o ambiente informado foi Administrativo/Escritório, não há acréscimo de tempo especial.",
        })

    novo_total_dias_especial = dias_liquidos + total_dias_bonus_especial
    df_especial = pd.DataFrame(linhas_especial)

    metas_pcd = [
        ("Deficiência Grave", 25 if sexo == "M" else 20),
        ("Deficiência Moderada", 29 if sexo == "M" else 24),
        ("Deficiência Leve (Ex: TEA Nível 1)", 33 if sexo == "M" else 28),
        ("Regra Comum Pós-Reforma", 35 if sexo == "M" else 30),
    ]

    linhas_pcd = []
    for grau, anos_exigidos in metas_pcd:
        dias_exigidos = int(round(anos_exigidos * 365.25))
        dias_falt_comum = max(0, dias_exigidos - dias_liquidos)
        dias_falt_esp = max(0, dias_exigidos - novo_total_dias_especial)
        linhas_pcd.append({
            "Modalidade": grau, "Tempo_Exigido": f"{anos_exigidos} anos",
            "Falta_Hoje_Tempo_Comum": "CUMPRIDO!" if dias_falt_comum == 0 else formatar_ymd(dias_falt_comum),
            "Falta_Hoje_Com_Bonus_PPP": "CUMPRIDO!" if dias_falt_esp == 0 else formatar_ymd(dias_falt_esp),
        })
    df_pcd = pd.DataFrame(linhas_pcd)

    teto_2026 = 8475.55
    piso_2026 = 1621.00
    salarios_corrigidos = []

    for comp, val_orig in sorted(remuneracoes_dict.items(), key=lambda x: list(reversed(x[0].split("/")))):
        mes_c, ano_c = map(int, comp.split("/"))
        teto_epoca = TETOS_INSS.get(ano_c, teto_2026)
        val_limitado = min(val_orig, teto_epoca)
        fator = FATOR_ATUALIZACAO_APROX.get(ano_c, 1.0)
        val_atual = min(val_limitado * fator, teto_2026)
        salarios_corrigidos.append(val_atual)

    if salarios_corrigidos:
        media_100 = sum(salarios_corrigidos) / len(salarios_corrigidos)
        salarios_ord = sorted(salarios_corrigidos, reverse=True)
        qtd_80 = max(1, int(round(len(salarios_ord) * 0.8)))
        media_80_maiores = sum(salarios_ord[:qtd_80]) / qtd_80
    else:
        media_100 = 0.0
        media_80_maiores = 0.0

    anos_contrib_atual = int(dias_liquidos // 365.25)
    excedente_anos = max(0, anos_contrib_atual - (20 if sexo == "M" else 15))
    coef_reforma = min(1.0, 0.60 + (0.02 * excedente_anos))

    rmi_regra_comum_hoje = max(piso_2026, min(teto_2026, media_100 * coef_reforma)) if media_100 > 0 else 0.0
    rmi_regra_pcd_100 = max(piso_2026, min(teto_2026, media_80_maiores)) if media_80_maiores > 0 else 0.0

    datas_inicio_dt = []
    for v in vinculos:
        if v.get("Data_Admissao"):
            try:
                datas_inicio_dt.append(datetime.strptime(v["Data_Admissao"], "%d/%m/%Y"))
            except ValueError:
                pass
    for comp in remuneracoes_dict.keys():
        try:
            mes_c, ano_c = map(int, comp.split("/"))
            datas_inicio_dt.append(datetime(ano_c, mes_c, 1))
        except ValueError:
            pass
    dt_primeira_contrib = min(datas_inicio_dt) if datas_inicio_dt else None

    blocos_apos, texto_blocos = calcular_blocos_aposentadoria(
        sexo=sexo,
        dt_nasc=dt_nasc,
        dias_liquidos=dias_liquidos,
        media_100=media_100,
        media_80_maiores=media_80_maiores,
        piso_2026=piso_2026,
        teto_2026=teto_2026,
        vinculos=vinculos,
        ambiente_operacional=ambiente_operacional,
        total_dias_bonus_especial=total_dias_bonus_especial,
        possui_pcd=possui_pcd,
        dt_primeira_contrib=dt_primeira_contrib,
    )

    linhas_simulacoes_resumo = [
        {"Indicador": "--- SIMULAÇÕES POR MODALIDADE DE APOSENTADORIA ---", "Valor": "---"}
    ]
    for b in blocos_apos:
        pend_str = " | ".join(b["pendencias_vermelho"])
        linhas_simulacoes_resumo.append({
            "Indicador": f"Simulação — {b['modalidade']}",
            "Valor": f"Projeção: {b['tempo_estimado']} | Valor estimado: {b['estimativa_valor']} | O que falta: {pend_str}",
        })
    df_resumo_completo = pd.concat([df_resumo, pd.DataFrame(linhas_simulacoes_resumo)], ignore_index=True)

    df_financeiro = pd.DataFrame([
        {"Metrica_Financeira": "Competências Extraídas (Desde 07/1994)", "Valor_Estimado": f"{len(salarios_corrigidos)} meses"},
        {"Metrica_Financeira": "Teto Oficial INSS Vigente (2026)", "Valor_Estimado": f"R$ {teto_2026:,.2f}"},
        {"Metrica_Financeira": "Média de 100% dos Salários (Regra Geral)", "Valor_Estimado": f"R$ {media_100:,.2f}"},
        {"Metrica_Financeira": "Média dos 80% Maiores Salários (Regra PCD LC 142)", "Valor_Estimado": f"R$ {media_80_maiores:,.2f}"},
        {"Metrica_Financeira": f"Estimativa RMI Regra Comum (Coeficiente {int(coef_reforma*100)}%)", "Valor_Estimado": f"R$ {rmi_regra_comum_hoje:,.2f}"},
        {"Metrica_Financeira": "Estimativa RMI Aposentadoria PCD (100% da Média)", "Valor_Estimado": f"R$ {rmi_regra_pcd_100:,.2f}"},
        {"Metrica_Financeira": "Diferença Mensal a Favor da Regra PCD", "Valor_Estimado": f"+ R$ {max(0, rmi_regra_pcd_100 - rmi_regra_comum_hoje):,.2f} / mês"},
    ])

    erros_lista = [v for v in vinculos if "ERRO" in v["Status_Auditoria"] or "ALERTA" in v["Status_Auditoria"]]
    texto_parecer = f"PARECER TÉCNICO PREVIDENCIÁRIO E AUDITORIA DE CNIS\nSegurado(a): {nome_segurado} | Idade Atual: {idade_atual}\n\n1. TEMPO LÍQUIDO DE CONTRIBUIÇÃO\nTempo líquido comprovado hoje: {formatar_ymd(dias_liquidos)} ({dias_liquidos} dias), já descontados {dias_concomitantes} dias concomitantes.\n\n2. PENDÊNCIAS NO MEU INSS\n"
    if erros_lista:
        for err in erros_lista:
            texto_parecer += f"- Vínculo {err['Seq']} ({err['Nome_Empresa']}): {err['Status_Auditoria']}. Ação: {err['Plano_Acao_INSS']}\n"
    else:
        texto_parecer += "- Nenhuma pendência impeditiva crítica encontrada.\n"

    texto_parecer += f"\nBLOCOS POR TIPO DE APOSENTADORIA\n{texto_blocos}\n"

    texto_parecer += "\n3. ANÁLISE ESPECIAL E PCD (LC 142/2013)\n"
    if ambiente_operacional and total_dias_bonus_especial > 0:
        texto_parecer += f"- Conversão Especial (PPP): Acréscimo estimado de {formatar_ymd(total_dias_bonus_especial)}. Solicitar PPP/LTCAT e conferir código de ocorrência (01 a 04) na GFIP/eSocial.\n"
    else:
        texto_parecer += "- Conversão Especial (PPP): Perfil Administrativo/Escritório selecionado (sem acréscimo automático de insalubridade/periculosidade).\n"

    if possui_pcd:
        texto_parecer += f"- Regra PCD (LC 142/2013): Direito à redução de tempo (25, 29 ou 33 anos H / 20, 24 ou 28 anos M) sem idade mínima e com média dos 80% maiores salários (100%), elevando a estimativa de R$ {rmi_regra_comum_hoje:,.2f} para R$ {rmi_regra_pcd_100:,.2f} (+ R$ {max(0, rmi_regra_pcd_100 - rmi_regra_comum_hoje):,.2f}/mês).\n"
    else:
        texto_parecer += f"- Regra PCD (LC 142/2013 — Referência): Caso venha a comprovar impedimento de longo prazo com avaliação biopsicossocial, a estimativa de benefício seria R$ {rmi_regra_pcd_100:,.2f} (100% da média dos 80% maiores salários), sem exigência de idade mínima.\n"

    df_parecer_placeholder = pd.DataFrame([{"Parecer_Tecnico_Completo": texto_parecer}])

    with pd.ExcelWriter(destino_excel, engine="openpyxl") as writer:
        abas_dados = [
            ("1. 📋 CNIS EXTRAÍDO", df_vinculos),
            ("2. ⏱️ TEMPO LÍQUIDO", df_resumo_completo),
            ("3. ⚠️ APOSENT. ESPECIAL", df_especial),
            ("4. ♿ REGRA PCD (LC 142)", df_pcd),
            ("5. 💰 VALOR ESTIMADO (RMI)", df_financeiro),
            ("6. ✅ PARECER FINAL", df_parecer_placeholder),
        ]

        fill_header = PatternFill(start_color="0F293A", end_color="0F293A", fill_type="solid")
        fill_subhdr = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
        fill_destaque_ouro = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        font_header = Font(name="Calibri", size=11, bold=True, color="F3D06B")
        font_subhdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        fill_zebra = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
        fill_branco = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        fill_nota = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        fill_selo_acao = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        font_selo_acao = Font(name="Calibri", size=10, bold=True, color="92400E")
        fill_selo_info = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        font_selo_info = Font(name="Calibri", size=10, bold=True, color="1E40AF")
        fill_selo_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        font_selo_ok = Font(name="Calibri", size=10, bold=True, color="166534")

        font_dados = Font(name="Calibri", size=10, color="1E293B")
        font_label_azul = Font(name="Calibri", size=10, bold=True, color="0F293A")
        font_nota = Font(name="Calibri", size=8.5, color="64748B")

        borda_fina = Side(border_style="thin", color="CBD5E1")
        borda_ouro = Side(border_style="medium", color="C59B27")
        borda_grade = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)
        borda_destaque = Border(left=borda_fina, right=borda_fina, top=borda_ouro, bottom=borda_ouro)

        for nome_aba, df_atual in abas_dados:
            if nome_aba == "2. ⏱️ TEMPO LÍQUIDO":
                # Escreve os 5 indicadores principais em B2:C7 (que virarão B5:C10 após insert_rows(1,3))
                df_resumo.to_excel(writer, index=False, sheet_name=nome_aba, startrow=1, startcol=1)
                ws = writer.sheets[nome_aba]
                ws.views.sheetView[0].showGridLines = False

                # Larguras otimizadas para caber na tela sem cortar a última coluna
                ws.column_dimensions["A"].width = 12
                ws.column_dimensions["B"].width = 40
                ws.column_dimensions["C"].width = 46
                ws.column_dimensions["D"].width = 3
                ws.column_dimensions["E"].width = 32
                ws.column_dimensions["F"].width = 30
                ws.column_dimensions["G"].width = 22
                ws.column_dimensions["H"].width = 28
                ws.column_dimensions["I"].width = 72

                ws.row_dimensions[1].height = 12
                ws.row_dimensions[2].height = 26
                for col_idx in (2, 3):
                    ch = ws.cell(row=2, column=col_idx)
                    ch.fill = fill_header
                    ch.font = font_header
                    ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    ch.border = borda_grade

                for r_idx in range(3, 8):
                    is_total_liquido = (r_idx == 7)
                    fill_r = fill_destaque_ouro if is_total_liquido else (fill_zebra if r_idx % 2 == 1 else fill_branco)
                    borda_r = borda_destaque if is_total_liquido else borda_grade
                    for c_idx in (2, 3):
                        cel = ws.cell(row=r_idx, column=c_idx)
                        cel.fill = fill_r
                        cel.font = font_label_azul if is_total_liquido else font_dados
                        cel.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center", wrap_text=True)
                        cel.border = borda_r

                # Painel lateral de Simulações por Modalidade em E2:I7 (virará E5:I10 após insert_rows(1,3))
                ws.merge_cells("E2:I2")
                cel_sim_hdr = ws.cell(row=2, column=5, value="--- SIMULAÇÕES POR MODALIDADE DE APOSENTADORIA ---")
                cel_sim_hdr.fill = fill_header
                cel_sim_hdr.font = font_header
                cel_sim_hdr.alignment = Alignment(horizontal="center", vertical="center")
                for c_idx in range(5, 10):
                    ws.cell(row=2, column=c_idx).fill = fill_header
                    ws.cell(row=2, column=c_idx).border = borda_grade

                headers_sim = [
                    "Modalidade",
                    "Lei que dispõe sobre essa análise",
                    "Projeção (ano completo)",
                    "Valor estimado do benefício",
                    "O que falta para se aposentar?",
                ]
                ws.row_dimensions[3].height = 38
                for offset, h_txt in enumerate(headers_sim):
                    c_idx = 5 + offset
                    cel = ws.cell(row=3, column=c_idx, value=h_txt)
                    cel.fill = fill_subhdr
                    cel.font = font_subhdr
                    cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cel.border = borda_grade

                # Garante nivelamento exato das linhas 4..7 (com PCD sempre na linha 7 nivelada com TEMPO LÍQUIDO)
                for idx_b, b in enumerate(blocos_apos):
                    r_sim = 4 + idx_b
                    is_pcd_row = ("PCD" in b["modalidade"])
                    fill_r = fill_destaque_ouro if is_pcd_row else (fill_branco if idx_b % 2 == 0 else fill_zebra)
                    borda_r = borda_destaque if is_pcd_row else borda_grade

                    c_mod = ws.cell(row=r_sim, column=5, value=b["modalidade"])
                    c_mod.fill = fill_header
                    c_mod.font = font_header
                    c_mod.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    c_mod.border = borda_r

                    vals_sim = [
                        b["base_legal"],
                        b["tempo_estimado"],
                        b["estimativa_valor"],
                        b["observacao_detalhada"],
                    ]
                    for offset, v_txt in enumerate(vals_sim):
                        c_cur = ws.cell(row=r_sim, column=6 + offset, value=v_txt)
                        c_cur.fill = fill_r
                        c_cur.font = font_label_azul if (is_pcd_row and offset == 2) else font_dados
                        c_cur.alignment = Alignment(
                            horizontal="left" if offset in (0, 3) else "center",
                            vertical="center",
                            wrap_text=True,
                        )
                        c_cur.border = borda_r

                    # Altura generosa calculada pelo tamanho do texto da coluna I (largura 72)
                    obs_len = len(str(b["observacao_detalhada"]))
                    linhas_est = max(2, (obs_len // 64) + 1)
                    altura_linha = max(46, linhas_est * 16 + 10)
                    atual_h = ws.row_dimensions[r_sim].height or 0
                    if altura_linha > atual_h:
                        ws.row_dimensions[r_sim].height = altura_linha

                # Garante que a linha 3 (primeira linha de dados da esquerda + cabeçalho da direita) tenha folga
                if (ws.row_dimensions[3].height or 0) < 42:
                    ws.row_dimensions[3].height = 42
                continue

            if nome_aba == "6. ✅ PARECER FINAL":
                ws = writer.book.create_sheet(title=nome_aba)
                ws.views.sheetView[0].showGridLines = False
                ws.column_dimensions["A"].width = 4
                ws.column_dimensions["B"].width = 34
                ws.column_dimensions["C"].width = 34
                ws.column_dimensions["D"].width = 22
                ws.column_dimensions["E"].width = 28
                ws.column_dimensions["F"].width = 62

                ws.row_dimensions[1].height = 15

                def _banner_secao(row_num: int, titulo_sec: str):
                    ws.row_dimensions[row_num].height = 24
                    ws.merge_cells(start_row=row_num, start_column=2, end_row=row_num, end_column=6)
                    c_tit = ws.cell(row=row_num, column=2, value=titulo_sec)
                    c_tit.fill = fill_header
                    c_tit.font = font_header
                    c_tit.alignment = Alignment(horizontal="left", vertical="center")
                    for cc in range(2, 7):
                        ws.cell(row=row_num, column=cc).fill = fill_header
                        ws.cell(row=row_num, column=cc).border = borda_grade

                _banner_secao(2, "1. IDENTIFICAÇÃO DO SEGURADO E TEMPO LÍQUIDO APURADO")

                qtd_vinc_total = len(vinculos)
                qtd_criticos = len(erros_lista)
                qtd_regulares = max(0, qtd_vinc_total - qtd_criticos)
                if qtd_vinc_total == 0:
                    status_geral_cnis = "Nenhum vínculo identificado no extrato"
                elif qtd_criticos > 0:
                    status_geral_cnis = f"{qtd_regulares} vínculos regulares + {qtd_criticos} vínculo(s) com pendência crítica"
                else:
                    status_geral_cnis = f"{qtd_vinc_total} vínculos regulares sem pendência crítica"

                desc_concom = (
                    f"{dias_concomitantes} dias concomitantes descontados (bruto: {dias_brutos:,} dias)".replace(",", ".")
                    if dias_concomitantes > 0
                    else f"Sem dias concomitantes (bruto: {dias_brutos:,} dias)".replace(",", ".")
                )

                linhas_b1 = [
                    (
                        "Segurado(a)",
                        nome_segurado or "Não informado",
                        "Idade / Nascimento",
                        f"{idade_atual} ({data_nascimento})" if data_nascimento else idade_atual,
                    ),
                    (
                        "Tempo Líquido Comprovado",
                        f"{formatar_ymd(dias_liquidos)} ({dias_liquidos:,} dias)".replace(",", "."),
                        "Desconto Concomitância",
                        desc_concom,
                    ),
                    (
                        "Média Salarial (100% Geral)",
                        f"{_fmt_brl(media_100)} ({len(salarios_corrigidos)} competências desde 07/1994)",
                        "Média 80% Maiores (PCD)",
                        f"{_fmt_brl(media_80_maiores)} | Teto INSS 2026: {_fmt_brl(teto_2026)}",
                    ),
                    (
                        "Perfil / Ambiente Informado",
                        "Operacional / Área de Risco" if ambiente_operacional else "Administrativo / Escritório",
                        "Status Geral do CNIS",
                        status_geral_cnis,
                    ),
                ]

                for idx_r1, (lbl_e, val_e, lbl_d, val_d) in enumerate(linhas_b1):
                    r_cur = 3 + idx_r1
                    ws.row_dimensions[r_cur].height = 24
                    ws.merge_cells(start_row=r_cur, start_column=5, end_row=r_cur, end_column=6)
                    fill_r = fill_zebra if idx_r1 % 2 == 0 else fill_branco

                    c2 = ws.cell(row=r_cur, column=2, value=lbl_e)
                    c3 = ws.cell(row=r_cur, column=3, value=val_e)
                    c4 = ws.cell(row=r_cur, column=4, value=lbl_d)
                    c5 = ws.cell(row=r_cur, column=5, value=val_d)

                    for cc in range(2, 7):
                        cel = ws.cell(row=r_cur, column=cc)
                        cel.fill = fill_r
                        cel.border = borda_grade
                        cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

                    c2.font = font_label_azul
                    c3.font = font_label_azul if idx_r1 == 1 else font_dados
                    c4.font = font_label_azul
                    c5.font = font_dados

                ws.row_dimensions[7].height = 10

                _banner_secao(8, "2. PENDÊNCIAS E PROVIDÊNCIAS PRIORITÁRIAS NO MEU INSS")

                r_hdr2 = 9
                ws.row_dimensions[r_hdr2].height = 24
                cols_b2 = [
                    "Vínculo / Empresa",
                    "Ocorrência Identificada",
                    "Gravidade",
                    "Impacto no Cálculo",
                    "Plano de Ação Recomendado",
                ]
                for offset, h_txt in enumerate(cols_b2):
                    cel = ws.cell(row=r_hdr2, column=2 + offset, value=h_txt)
                    cel.fill = fill_subhdr
                    cel.font = font_subhdr
                    cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cel.border = borda_grade

                linhas_pend_tabela = []
                for err in erros_lista:
                    detalhe_datas = ""
                    if err.get("Data_Admissao"):
                        detalhe_datas = f" (admissão {err['Data_Admissao']}, últ. remun. {err.get('Ultima_Remun') or '-'})"
                    linhas_pend_tabela.append({
                        "vinc": f"Vínculo {err['Seq']} — {err['Nome_Empresa']}",
                        "ocorr": f"{err['Status_Auditoria'].replace('ERRO CRÍTICO: ', '').replace('ALERTA: ', '')}{detalhe_datas}",
                        "grav": "AÇÃO NECESSÁRIA",
                        "imp": "Bloqueio / pendência de acerto automático",
                        "acao": err["Plano_Acao_INSS"],
                    })

                vinc_info = [
                    v for v in vinculos
                    if "INFO:" in v["Status_Auditoria"] or "ATENÇÃO:" in v["Status_Auditoria"] or "OPORTUNIDADE:" in v["Status_Auditoria"]
                ]
                if vinc_info:
                    seqs_str = ", ".join(str(v["Seq"]) for v in vinc_info)
                    inds_set = []
                    for v in vinc_info:
                        for token in str(v.get("Indicadores", "")).split(","):
                            tk = token.strip()
                            if tk and tk != "Sem Pendência" and tk not in inds_set:
                                inds_set.append(tk)
                    inds_txt = " / ".join(inds_set) if inds_set else "Indicadores de jornada / remuneração"
                    if ambiente_operacional:
                        linhas_pend_tabela.append({
                            "vinc": f"Vínculos {seqs_str} — Setor Operacional / Risco",
                            "ocorr": f"Indicadores {inds_txt}",
                            "grav": "OPORTUNIDADE PPP",
                            "imp": f"Acréscimo potencial de {formatar_ymd(total_dias_bonus_especial)} até 13/11/2019",
                            "acao": "Solicitar PPP e LTCAT às empresas e conferir código de ocorrência GFIP/eSocial.",
                        })
                    else:
                        linhas_pend_tabela.append({
                            "vinc": f"Vínculos {seqs_str} — Setor Industrial / Óleo & Gás (Adm.)",
                            "ocorr": f"Indicadores {inds_txt}",
                            "grav": "INFORMATIVO",
                            "imp": "Sem conversão especial (cargo administrativo)",
                            "acao": "Manter documentação funcional; acréscimo especial (1,4) só se houver PPP comprovando exposição a agente nocivo.",
                        })

                if not linhas_pend_tabela:
                    linhas_pend_tabela.append({
                        "vinc": "Todos os vínculos auditados",
                        "ocorr": "Nenhuma divergência crítica ou indicador impeditivo localizado",
                        "grav": "REGULAR",
                        "imp": "Cômputo integral do tempo líquido apurado",
                        "acao": "Manter CTPS, holerites e comprovantes de recolhimento arquivados para eventual conferência.",
                    })

                r_cursor = 10
                for idx_p, item_p in enumerate(linhas_pend_tabela):
                    ws.row_dimensions[r_cursor].height = 38
                    fill_r = fill_zebra if idx_p % 2 == 0 else fill_branco
                    vals_p = [item_p["vinc"], item_p["ocorr"], item_p["grav"], item_p["imp"], item_p["acao"]]
                    for offset, v_txt in enumerate(vals_p):
                        cc = 2 + offset
                        cel = ws.cell(row=r_cursor, column=cc, value=v_txt)
                        cel.border = borda_grade
                        if offset == 2:
                            if v_txt == "AÇÃO NECESSÁRIA":
                                cel.fill = fill_selo_acao
                                cel.font = font_selo_acao
                            elif v_txt in ("INFORMATIVO", "OPORTUNIDADE PPP"):
                                cel.fill = fill_selo_info
                                cel.font = font_selo_info
                            else:
                                cel.fill = fill_selo_ok
                                cel.font = font_selo_ok
                            cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        else:
                            cel.fill = fill_r
                            cel.font = font_label_azul if offset == 0 else font_dados
                            cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    r_cursor += 1

                ws.row_dimensions[r_cursor].height = 10
                r_cursor += 1

                _banner_secao(r_cursor, "3. PROJEÇÃO COMPARATIVA POR MODALIDADE DE APOSENTADORIA")
                r_cursor += 1

                ws.row_dimensions[r_cursor].height = 24
                cols_b3 = [
                    "Modalidade de Aposentadoria",
                    "Base Legal",
                    "Previsão / Tempo Faltante",
                    "RMI Estimada (Hoje)",
                    "Requisitos e Observações Técnicas",
                ]
                for offset, h_txt in enumerate(cols_b3):
                    cel = ws.cell(row=r_cursor, column=2 + offset, value=h_txt)
                    cel.fill = fill_subhdr
                    cel.font = font_subhdr
                    cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cel.border = borda_grade
                r_cursor += 1

                for idx_m, b in enumerate(blocos_apos):
                    ws.row_dimensions[r_cursor].height = 42
                    fill_r = fill_zebra if idx_m % 2 == 0 else fill_branco
                    prev_txt = f"{b['tempo_estimado']}*" if "PCD" in b["modalidade"] else b["tempo_estimado"]
                    vals_m = [
                        b["modalidade"],
                        b["base_legal_curta"],
                        prev_txt,
                        b["estimativa_valor_brl"],
                        b["observacao_detalhada"],
                    ]
                    for offset, v_txt in enumerate(vals_m):
                        cc = 2 + offset
                        cel = ws.cell(row=r_cursor, column=cc, value=v_txt)
                        cel.fill = fill_r
                        cel.border = borda_grade
                        if offset == 0:
                            cel.font = font_label_azul
                            cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        elif offset == 3:
                            cel.font = font_label_azul
                            cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        elif offset in (1, 2):
                            cel.font = font_dados
                            cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        else:
                            cel.font = font_dados
                            cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    r_cursor += 1

                ws.row_dimensions[r_cursor].height = 10
                r_cursor += 1

                _banner_secao(r_cursor, "4. CONCLUSÃO TÉCNICA E DIRETRIZES ESTRATÉGICAS")
                r_cursor += 1

                dif_pcd_brl = _fmt_brl(max(0.0, rmi_regra_pcd_100 - rmi_regra_comum_hoje))
                conclusoes = [
                    (
                        "Enquadramento Especial (PPP)",
                        (
                            f"Com o perfil Operacional / Área de Risco informado, estima-se acréscimo de {formatar_ymd(total_dias_bonus_especial)} "
                            f"(fator {fator_conv:.1f} até 13/11/2019), sujeito à apresentação de PPP/LTCAT emitido pelo empregador."
                            if (ambiente_operacional and total_dias_bonus_especial > 0)
                            else f"Com o perfil Administrativo/Escritório informado, não há conversão de tempo especial (fator {fator_conv:.1f}). Caso possua PPP técnico comprovando exposição habitual a agentes nocivos antes de 13/11/2019, o tempo líquido poderá ser recalculado."
                        ),
                    ),
                    (
                        "Vantagem Comparativa PCD (LC 142/2013)",
                        (
                            f"Caso se enquadre na condição de Pessoa com Deficiência mediante perícia biopsicossocial do INSS, a regra aplica 100% da média dos 80% maiores salários ({_fmt_brl(rmi_regra_pcd_100)} contra {_fmt_brl(rmi_regra_comum_hoje)} na regra comum atual de {int(coef_reforma*100)}%), elevando o benefício em +{dif_pcd_brl}/mês e antecipando a data em até 9 a 10 anos."
                            if possui_pcd
                            else f"Simulação referencial: caso possua impedimento de longo prazo mediante avaliação biopsicossocial do INSS, a regra aplica 100% da média dos 80% maiores salários ({_fmt_brl(rmi_regra_pcd_100)} contra {_fmt_brl(rmi_regra_comum_hoje)} na regra comum), sem idade mínima."
                        ),
                    ),
                    (
                        "Projeção Futura pelo Teto do INSS",
                        f"Mantendo recolhimentos pelo teto previdenciário ({_fmt_brl(teto_2026)} em 2026) até atingir 40 anos de contribuição, a média atualizada tende a convergir para o teto integral do INSS, reduzindo o impacto das remunerações iniciais anteriores a 2010.",
                    ),
                ]

                for idx_c, (tit_c, txt_c) in enumerate(conclusoes):
                    ws.row_dimensions[r_cursor].height = 38
                    ws.merge_cells(start_row=r_cursor, start_column=3, end_row=r_cursor, end_column=6)
                    fill_r = fill_zebra if idx_c % 2 == 0 else fill_branco
                    c_lbl = ws.cell(row=r_cursor, column=2, value=tit_c)
                    c_txt = ws.cell(row=r_cursor, column=3, value=txt_c)
                    for cc in range(2, 7):
                        cel = ws.cell(row=r_cursor, column=cc)
                        cel.fill = fill_r
                        cel.border = borda_grade
                        cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    c_lbl.font = font_label_azul
                    c_txt.font = font_dados
                    r_cursor += 1

                ws.row_dimensions[r_cursor].height = 10
                r_cursor += 1

                ws.row_dimensions[r_cursor].height = 22
                ws.merge_cells(start_row=r_cursor, start_column=2, end_row=r_cursor, end_column=6)
                c_nota = ws.cell(
                    row=r_cursor,
                    column=2,
                    value="Nota Metodológica: Simulação técnico-informativa elaborada com base exclusiva nos dados extraídos do CNIS e na legislação previdenciária vigente em 2026 (EC 103/2019, Lei 8.213/1991 e LC 142/2013). Não substitui protocolo oficial perante o INSS.",
                )
                for cc in range(2, 7):
                    cel = ws.cell(row=r_cursor, column=cc)
                    cel.fill = fill_nota
                    cel.border = borda_grade
                    cel.font = font_nota
                    cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                continue

            # Demais abas: 1, 3, 4 e 5
            df_atual.to_excel(writer, index=False, sheet_name=nome_aba, startrow=1, startcol=1)
            ws = writer.sheets[nome_aba]
            ws.views.sheetView[0].showGridLines = False
            ws.column_dimensions["A"].width = 4
            ws.row_dimensions[1].height = 14
            ws.row_dimensions[2].height = 26

            for col_idx in range(2, len(df_atual.columns) + 2):
                cell_h = ws.cell(row=2, column=col_idx)
                cell_h.fill = fill_header
                cell_h.font = font_header
                cell_h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell_h.border = borda_grade

            for row_idx in range(3, len(df_atual) + 3):
                max_linhas = 1
                for col_idx in range(2, len(df_atual.columns) + 2):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    texto_cel = str(cell.value or "")
                    cell.font = font_dados
                    cell.border = borda_grade
                    if row_idx % 2 == 1:
                        cell.fill = fill_zebra
                    if nome_aba == "1. 📋 CNIS EXTRAÍDO" and col_idx == 13:
                        if "ERRO" in texto_cel or "ALERTA" in texto_cel:
                            cell.fill = fill_selo_acao
                            cell.font = font_selo_acao
                        elif "INFO" in texto_cel or "OPORTUNIDADE" in texto_cel:
                            cell.fill = fill_selo_info
                            cell.font = font_selo_info
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    linhas_texto = texto_cel.count("\n") + 1 + (len(texto_cel) // 65)
                    max_linhas = max(max_linhas, linhas_texto)

                ws.row_dimensions[row_idx].height = max(24, max_linhas * 16)

            for col_idx in range(2, len(df_atual.columns) + 2):
                col_letter = ws.cell(row=2, column=col_idx).column_letter
                max_len = max(
                    (len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(2, len(df_atual) + 3)),
                    default=12
                )
                ws.column_dimensions[col_letter].width = min(max(max_len + 5, 16), 48)

        cores_abas = {
            "1. 📋 CNIS EXTRAÍDO": "0F293A",
            "2. ⏱️ TEMPO LÍQUIDO": "C59B27",
            "3. ⚠️ APOSENT. ESPECIAL": "D97706",
            "4. ♿ REGRA PCD (LC 142)": "1D4ED8",
            "5. 💰 VALOR ESTIMADO (RMI)": "15803D",
            "6. ✅ PARECER FINAL": "7F1D1D",
        }

        for titulo_aba, cor_hex in cores_abas.items():
            if titulo_aba in writer.sheets:
                writer.sheets[titulo_aba].sheet_properties.tabColor = cor_hex

        writer.book.active = writer.sheets["1. 📋 CNIS EXTRAÍDO"]

    return texto_parecer
