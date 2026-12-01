from datetime import date

def calcular_simulacoes_previdenciarias(
    data_nascimento: date,
    dias_liquidos: int,
    media_100: float,
    media_80_pcd: float,
    teto_inss: float = 8475.55,
    sexo: str = "M",
    data_ref: date | None = None,
) -> list[dict]:
    """Retorna as 4 modalidades com base legal, tempo/ano estimado, RMI e requisitos."""
    if data_ref is None:
        data_ref = date.today()

    idade_atual = (data_ref - data_nascimento).days / 365.25
    tempo_contrib = dias_liquidos / 365.25

    # Parâmetros de referência para sexo masculino (ajustáveis caso sexo == "F")
    min_contrib_transicao = 35.0 if sexo.upper() == "M" else 30.0
    idade_alvo = 65.0 if sexo.upper() == "M" else 62.0
    pontos_alvo = 105.0 if sexo.upper() == "M" else 100.0

    # 1. Regra dos Pontos (Art. 15 da EC 103/2019): cada ano contínuo soma +2 pontos
    pontos_atuais = idade_atual + tempo_contrib
    faltam_pontos = max(0.0, pontos_alvo - pontos_atuais)
    anos_para_pontos = faltam_pontos / 2.0
    ano_pontos = round(data_ref.year + anos_para_pontos)
    faltam_contrib_min = max(0.0, min_contrib_transicao - tempo_contrib)

    # 2. Idade Mínima Progressiva (Art. 16 da EC 103/2019 e art. 188-J do Decreto 3.048/1999)
    anos_para_idade = max(0.0, idade_alvo - idade_atual)
    ano_idade = round(data_ref.year + anos_para_idade)

    # 3. Aposentadoria Programada / Por Idade (Art. 19 da EC 103/2019 e art. 48 da Lei 8.213/1991)
    min_contrib_idade = 15.0
    tempo_ok_idade = tempo_contrib >= min_contrib_idade
    status_tempo_idade = (
        f"requisito de {min_contrib_idade:.0f} anos já cumprido"
        if tempo_ok_idade
        else f"faltam {min_contrib_idade - tempo_contrib:.1f} anos de contribuição"
    )

    # 4. Aposentadoria PCD (Art. 3º da LC 142/2013 e art. 70-B do Decreto 3.048/1999)
    # Homem: Leve = 33a, Moderado = 29a, Grave = 25a
    faltam_leve = max(0.0, 33.0 - tempo_contrib)
    faltam_mod = max(0.0, 29.0 - tempo_contrib)
    faltam_grave = max(0.0, 25.0 - tempo_contrib)
    ano_pcd_leve = round(data_ref.year + faltam_leve)

    rmi_comum_fmt = f"R$ {min(media_100, teto_inss):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    rmi_pcd_fmt = f"R$ {min(media_80_pcd, teto_inss):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    return [
        {
            "modalidade": "Regra dos Pontos (Transição)",
            "lei": "Art. 15 da Emenda Constitucional nº 103/2019 (Reforma da Previdência)",
            "projecao": f"~{anos_para_pontos:.1f} anos ({ano_pontos})",
            "valor_estimado": f"{rmi_comum_fmt} (Coef. 100%)",
            "o_que_falta": (
                f"Exige no mínimo {min_contrib_transicao:.0f} anos de contribuição e {pontos_alvo:.0f} pontos (idade + tempo). "
                f"Hoje faltam {faltam_contrib_min:.1f} anos de contribuição e ~{anos_para_pontos:.1f} anos de trabalho contínuo para {pontos_alvo:.0f} pontos."
            ),
        },
        {
            "modalidade": "Idade Mínima Progressiva (Transição)",
            "lei": "Art. 16 da EC nº 103/2019 e art. 188-J do Decreto nº 3.048/1999",
            "projecao": f"~{anos_para_idade:.1f} anos ({ano_idade})",
            "valor_estimado": f"{rmi_comum_fmt} (Coef. 100%)",
            "o_que_falta": (
                f"Exige {idade_alvo:.0f} anos de idade (teto da tabela progressiva) e {min_contrib_transicao:.0f} anos de contribuição. "
                f"Hoje faltam {faltam_contrib_min:.1f} anos de contribuição e ~{anos_para_idade:.1f} anos para atingir {idade_alvo:.0f} anos."
            ),
        },
        {
            "modalidade": "Aposentadoria Programada / Por Idade",
            "lei": "Art. 19 da EC nº 103/19 e art. 48 da Lei nº 8.213/1991",
            "projecao": f"~{anos_para_idade:.1f} anos ({ano_idade})",
            "valor_estimado": f"{rmi_comum_fmt} (Coef. 100%)",
            "o_que_falta": (
                f"Exige {idade_alvo:.0f} anos de idade e {min_contrib_idade:.0f} anos de contribuição ({status_tempo_idade}). "
                f"Hoje faltam ~{anos_para_idade:.1f} anos para atingir a idade mínima de {idade_alvo:.0f} anos."
            ),
        },
        {
            "modalidade": "Aposentadoria PCD (LC 142/2013)",
            "lei": "Art. 3º da Lei Complementar nº 142/2013 e art. 70-B do Decreto nº 3.048/1999",
            "projecao": f"~{faltam_leve:.1f} anos ({ano_pcd_leve})",
            "valor_estimado": f"{rmi_pcd_fmt} (100% da média 80% maiores)",
            "o_que_falta": (
                f"Não exige idade mínima. Faltam ~{faltam_leve:.1f} anos para Grau Leve (33a), ~{faltam_mod:.1f} anos para Moderado (29a) "
                f"ou ~{faltam_grave:.1f} anos para Grave (25a) — requer laudo médico e avaliação biopsicossocial."
            ),
        },
    ]
