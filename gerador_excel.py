from copy import copy
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def preencher_tabela_simulacoes_tempo_liquido(ws, simulacoes: list[dict]):
    navy_fill = PatternFill("solid", fgColor="0F293A")
    cream_fill = PatternFill("solid", fgColor="FFFDF5")
    white_fill = PatternFill("solid", fgColor="FFFFFF")

    font_banner = Font(name="Calibri", size=11, bold=True, color="F3D06B")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="F3D06B")
    font_mod = Font(name="Calibri", size=10, bold=True, color="F3D06B")
    font_body = Font(name="Calibri", size=10, bold=False, color="1E293B")

    ws.merge_cells("E5:I5")
    ws["E5"] = "--- SIMULAÇÕES POR MODALIDADE DE APOSENTADORIA ---"
    for c in range(5, 10):
        cell = ws.cell(5, c)
        cell.font = font_banner
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    headers = {
        6: "Lei que dispõe sobre essa análise",
        7: "Projeção - ano para aposentadoria completa",
        8: "Valor estimado benefício (simulação usando parâmetros de hoje até o final do período obrigatório)",
        9: "O que falta para se aposentar?",
    }
    for col_idx, text in headers.items():
        cell = ws.cell(6, col_idx, text)
        cell.font = font_hdr
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, item in enumerate(simulacoes[:4], start=7):
        row_fill = cream_fill if idx % 2 == 0 else white_fill
        c_mod = ws.cell(idx, 5, item["modalidade"])
        c_mod.font = font_mod
        c_mod.fill = navy_fill
        c_mod.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        valores = [item["lei"], item["projecao"], item["valor_estimado"], item["o_que_falta"]]
        for offset, val in enumerate(valores, start=6):
            cell = ws.cell(idx, offset, val)
            cell.font = font_body
            cell.fill = row_fill
            al = copy(cell.alignment)
            al.horizontal = "center" if offset in (7, 8) else "left"
            al.vertical = "center"
            al.wrap_text = True
            cell.alignment = al

        ws.row_dimensions[idx].height = 46

    ws.column_dimensions["E"].width = 34
    ws.column_dimensions["F"].width = 30
    ws.column_dimensions["G"].width = 22
    ws.column_dimensions["H"].width = 34
    ws.column_dimensions["I"].width = 110


def montar_parecer_final_estruturado(
    ws,
    dados_segurado: dict,
    pendencias: list[tuple],
    simulacoes: list[dict],
):
    # Limpa conteúdo antigo abaixo do cabeçalho (linhas 4+)
    for r in range(4, ws.max_row + 5):
        for c in range(1, 10):
            cell = ws.cell(r, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()

    navy_fill = PatternFill("solid", fgColor="0F293A")
    sub_navy_fill = PatternFill("solid", fgColor="1E3A5F")
    cream_fill = PatternFill("solid", fgColor="FFFDF5")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    amber_fill = PatternFill("solid", fgColor="FEF3C7")
    blue_fill = PatternFill("solid", fgColor="EFF6FF")

    thin = Side(style="thin", color="CBD5E1")
    gold = Side(style="medium", color="C59B27")
    amber_side = Side(style="thin", color="F59E0B")
    blue_side = Side(style="thin", color="93C5FD")

    grid_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    sec_border = Border(left=thin, right=thin, top=gold, bottom=gold)

    font_sec = Font(name="Calibri", size=11, bold=True, color="F3D06B")
    font_th = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_lbl = Font(name="Calibri", size=10, bold=True, color="0F293A")
    font_txt = Font(name="Calibri", size=10, bold=False, color="1E293B")
    font_amber = Font(name="Calibri", size=10, bold=True, color="92400E")
    font_blue = Font(name="Calibri", size=10, bold=True, color="1E40AF")

    def secao(row_idx: int, titulo: str):
        ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=6)
        ws.cell(row_idx, 2, titulo)
        for c in range(2, 7):
            cell = ws.cell(row_idx, c)
            cell.font = font_sec
            cell.fill = navy_fill
            cell.border = sec_border
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row_idx].height = 24

    secao(5, "1. IDENTIFICAÇÃO DO SEGURADO E TEMPO LÍQUIDO APURADO")
    linhas_b1 = [
        ("Segurado(a)", dados_segurado.get("nome", "-"), "Idade / Nascimento", dados_segurado.get("nascimento_idade", "-")),
        ("Tempo Líquido Comprovado", dados_segurado.get("tempo_liquido", "-"), "Desconto Concomitância", dados_segurado.get("concomitancia", "-")),
        ("Média Salarial (100% Geral)", dados_segurado.get("media_100", "-"), "Média 80% Maiores (PCD)", dados_segurado.get("media_pcd_teto", "-")),
        ("Perfil / Ambiente Informado", dados_segurado.get("ambiente", "-"), "Status Geral do CNIS", dados_segurado.get("status_cnis", "-")),
    ]
    for offset, (k1, v1, k2, v2) in enumerate(linhas_b1, start=6):
        fill = cream_fill if offset % 2 == 0 else white_fill
        ws.cell(offset, 2, k1)
        ws.cell(offset, 3, v1)
        ws.cell(offset, 4, k2)
        ws.merge_cells(start_row=offset, start_column=5, end_row=offset, end_column=6)
        ws.cell(offset, 5, v2)
        for c in range(2, 7):
            cell = ws.cell(offset, c)
            cell.font = font_lbl if c in (2, 4) else font_txt
            cell.fill = fill
            cell.border = grid_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1 if c in (2, 4) else 0)
        ws.row_dimensions[offset].height = 24

    secao(11, "2. PENDÊNCIAS E PROVIDÊNCIAS PRIORITÁRIAS NO MEU INSS")
    for idx_h, h in enumerate(["Vínculo / Empresa", "Ocorrência Identificada", "Gravidade", "Impacto no Cálculo", "Plano de Ação Recomendado"], start=2):
        cell = ws.cell(12, idx_h, h)
        cell.font = font_th
        cell.fill = sub_navy_fill
        cell.border = grid_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[12].height = 24

    for idx_p, (emp, ocor, grav, imp, acao, is_critico) in enumerate(pendencias, start=13):
        fill = cream_fill if idx_p % 2 == 1 else white_fill
        vals = [emp, ocor, grav, imp, acao]
        for col_i, val in enumerate(vals, start=2):
            cell = ws.cell(idx_p, col_i, val)
            if col_i == 4:
                cell.font = font_amber if is_critico else font_blue
                cell.fill = amber_fill if is_critico else blue_fill
                cell.border = Border(
                    left=amber_side if is_critico else blue_side,
                    right=amber_side if is_critico else blue_side,
                    top=amber_side if is_critico else blue_side,
                    bottom=amber_side if is_critico else blue_side,
                )
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.font = font_lbl if col_i == 2 else font_txt
                cell.fill = fill
                cell.border = grid_border
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1 if col_i == 2 else 0)
        ws.row_dimensions[idx_p].height = 38

    secao(16, "3. PROJEÇÃO COMPARATIVA POR MODALIDADE DE APOSENTADORIA")
    for idx_h, h in enumerate(["Modalidade de Aposentadoria", "Base Legal", "Previsão / Tempo Faltante", "RMI Estimada (Hoje)", "Requisitos e Observações Técnicas"], start=2):
        cell = ws.cell(17, idx_h, h)
        cell.font = font_th
        cell.fill = sub_navy_fill
        cell.border = grid_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[17].height = 24

    for idx_m, item in enumerate(simulacoes[:4], start=18):
        fill = cream_fill if idx_m % 2 == 0 else white_fill
        vals = [item["modalidade"], item["lei"], item["projecao"], item["valor_estimado"], item["o_que_falta"]]
        for col_i, val in enumerate(vals, start=2):
            cell = ws.cell(idx_m, col_i, val)
            cell.font = font_lbl if col_i == 2 else font_txt
            cell.fill = fill
            cell.border = grid_border
            cell.alignment = Alignment(
                horizontal="center" if col_i in (4, 5) else "left",
                vertical="center",
                wrap_text=True,
                indent=1 if col_i == 2 else 0,
            )
        ws.row_dimensions[idx_m].height = 42

    secao(23, "4. CONCLUSÃO TÉCNICA E DIRETRIZES ESTRATÉGICAS")
    conclusoes = [
        ("Enquadramento Especial (PPP)", "Com o perfil Administrativo/Escritório informado, não há conversão de tempo especial (fator 1,4). Caso possua PPP técnico comprovando exposição habitual a agentes nocivos antes de 13/11/2019, o tempo líquido poderá ser recalculado."),
        ("Vantagem Comparativa PCD (LC 142/2013)", "Caso se enquadre na condição de Pessoa com Deficiência mediante perícia biopsicossocial do INSS, a regra aplica 100% da média dos 80% maiores salários sobre a base calculada, antecipando o tempo mínimo exigido."),
        ("Projeção Futura pelo Teto do INSS", "Mantendo recolhimentos pelo teto previdenciário até atingir o tempo necessário para o coeficiente de 100%, a média atualizada tende a convergir para o teto vigente, reduzindo o peso de remunerações iniciais menores."),
    ]
    for idx_c, (tit, desc) in enumerate(conclusoes, start=24):
        fill = cream_fill if idx_c % 2 == 0 else white_fill
        ws.cell(idx_c, 2, tit)
        ws.merge_cells(start_row=idx_c, start_column=3, end_row=idx_c, end_column=6)
        ws.cell(idx_c, 3, desc)
        for c in range(2, 7):
            cell = ws.cell(idx_c, c)
            cell.font = font_lbl if c == 2 else font_txt
            cell.fill = fill
            cell.border = grid_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1 if c == 2 else 0)
        ws.row_dimensions[idx_c].height = 38

    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 28
    ws.column_dimensions["F"].width = 62


def aplicar_layout_dossie_workbook(wb, simulacoes: list[dict], dados_segurado: dict, pendencias: list[tuple]):
    if "2. ⏱️ TEMPO LÍQUIDO" in wb.sheetnames:
        preencher_tabela_simulacoes_tempo_liquido(wb["2. ⏱️ TEMPO LÍQUIDO"], simulacoes)
    if "6. ✅ PARECER FINAL" in wb.sheetnames:
        montar_parecer_final_estruturado(wb["6. ✅ PARECER FINAL"], dados_segurado, pendencias, simulacoes)
