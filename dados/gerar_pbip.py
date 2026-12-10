"""Gera o projeto do Power BI (powerbi/Budget2027.pbip): modelo de dados, medidas e páginas do relatório.

Uso:
    python dados/gerar_pbip.py

Abra powerbi/Budget2027.pbip no Power BI Desktop e clique em "Atualizar".
Os dados vêm de powerbi/dados/*.csv (gerados por dados/gerar_powerbi.py).
"""
import json, uuid
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
PBI = RAIZ / "powerbi"
PASTA_DADOS = str(PBI / "dados") + "\\"
NOME = "Budget2027"

MARINHO, MARINHO_ESC, MARINHO_MED, AZUL_CLARO, OURO, FUNDO = "#12305A", "#0A1F3D", "#1D4176", "#B4C3D6", "#D4B26A", "#F3F5F9"
MOEDA = '"R$" #,##0;-"R$" #,##0;"R$" 0'
PCT = "0.0%"


def gid(semente):
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "budget2027/" + semente))


def escrever(caminho, conteudo):
    caminho = PBI / caminho
    caminho.parent.mkdir(parents=True, exist_ok=True)
    if not isinstance(conteudo, str):
        conteudo = json.dumps(conteudo, ensure_ascii=False, indent=2)
    caminho.write_text(conteudo, encoding="utf-8")


# =====================================================================
# 1. Modelo de dados (model.bim)
# =====================================================================
def m_csv(arquivo, tipos, vazios):
    return [
        "let",
        f'    Fonte = Csv.Document(File.Contents(PastaDados & "{arquivo}"), [Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),',
        "    Cabecalho = Table.PromoteHeaders(Fonte, [PromoteAllScalars=true]),",
        f"    SemVazios = Table.ReplaceValue(Cabecalho, \"\", null, Replacer.ReplaceValue, {{{', '.join(json.dumps(c) for c in vazios)}}}),",
        f"    Tipos = Table.TransformColumnTypes(SemVazios, {{{', '.join('{' + json.dumps(c) + ', ' + t + '}' for c, t in tipos)}}}, \"en-US\")",
        "in",
        "    Tipos",
    ]


def col(nome, tipo, fmt=None, oculto=False, sort=None, resumo="none"):
    c = {"name": nome, "dataType": tipo, "sourceColumn": nome, "summarizeBy": resumo}
    if fmt: c["formatString"] = fmt
    if oculto: c["isHidden"] = True
    if sort: c["sortByColumn"] = sort
    return c


ITENS_COLS = [
    col("ItemID", "int64", oculto=True), col("Entidade", "string"), col("Tipo", "string"),
    col("Grupo", "string", sort="OrdemGrupo"), col("Item", "string"),
    col("OrdemGrupo", "int64", oculto=True), col("OrdemItem", "int64", oculto=True),
    col("Budget2027", "double", MOEDA, oculto=True), col("Budget2026", "double", MOEDA, oculto=True),
    col("Realizado2026JanOut", "double", MOEDA, oculto=True),
    col("Situacao", "string"), col("Premissa", "string"), col("Contas", "string"),
]
MENSAL_COLS = [
    col("ItemID", "int64", oculto=True), col("Mes", "int64", oculto=True),
    col("Previsto2027", "double", MOEDA, oculto=True), col("Realizado2027", "double", MOEDA, oculto=True),
    col("Realizado2026", "double", MOEDA, oculto=True),
]

MEDIDAS = [
    # (pasta, nome, DAX, formato)
    ("1 Budget", "Budget 2027", "SUM ( Itens[Budget2027] )", MOEDA),
    ("1 Budget", "Budget 2026", "SUM ( Itens[Budget2026] )", MOEDA),
    ("1 Budget", "Realizado 2026 jan-out", "SUM ( Itens[Realizado2026JanOut] )", MOEDA),
    ("1 Budget", "Variação vs 2026", "SUMX ( FILTER ( Itens, NOT ISBLANK ( Itens[Budget2026] ) ), Itens[Budget2027] - Itens[Budget2026] )", MOEDA),
    ("1 Budget", "Variação % vs 2026", "DIVIDE ( [Variação vs 2026], [Budget 2026] )", PCT),
    ("1 Budget", "Receitas Budget 2027", 'CALCULATE ( [Budget 2027], Itens[Tipo] = "Receita" )', MOEDA),
    ("1 Budget", "Despesas Budget 2027", 'CALCULATE ( [Budget 2027], Itens[Tipo] = "Despesa" )', MOEDA),
    ("1 Budget", "Resultado Budget 2027", "[Receitas Budget 2027] - [Despesas Budget 2027]", MOEDA),
    ("1 Budget", "Resultado Budget 2026", 'CALCULATE ( [Budget 2026], Itens[Tipo] = "Receita" ) - CALCULATE ( [Budget 2026], Itens[Tipo] = "Despesa" )', MOEDA),
    ("2 Mês a mês", "Previsto 2027", "SUM ( Mensal[Previsto2027] )", MOEDA),
    ("2 Mês a mês", "Realizado 2027", "SUM ( Mensal[Realizado2027] )", MOEDA),
    ("2 Mês a mês", "Realizado 2026", "SUM ( Mensal[Realizado2026] )", MOEDA),
    ("2 Mês a mês", "Meses fechados", "COALESCE ( CALCULATE ( MAX ( Mensal[Mes] ), REMOVEFILTERS (), NOT ISBLANK ( Mensal[Realizado2027] ) ), 0 )", "0"),
    ("2 Mês a mês", "Previsto acumulado", "VAR u = [Meses fechados] RETURN CALCULATE ( [Previsto 2027], KEEPFILTERS ( Meses[Mes] <= u ) )", MOEDA),
    ("2 Mês a mês", "Realizado acumulado", "VAR u = [Meses fechados] RETURN CALCULATE ( [Realizado 2027], KEEPFILTERS ( Meses[Mes] <= u ) )", MOEDA),
    ("2 Mês a mês", "Saldo acumulado",
     'SUMX ( VALUES ( Itens[Tipo] ), VAR p = [Previsto acumulado] VAR r = [Realizado acumulado] RETURN IF ( Itens[Tipo] = "Receita", r - p, p - r ) )', MOEDA),
    ("2 Mês a mês", "% Execução", "DIVIDE ( [Realizado acumulado], [Previsto acumulado] )", PCT),
    ("2 Mês a mês", "% do Budget anual", "DIVIDE ( [Realizado 2027], [Budget 2027] )", PCT),
    ("2 Mês a mês", "Receitas Previsto 2027", 'CALCULATE ( [Previsto 2027], Itens[Tipo] = "Receita" )', MOEDA),
    ("2 Mês a mês", "Despesas Previsto 2027", 'CALCULATE ( [Previsto 2027], Itens[Tipo] = "Despesa" )', MOEDA),
    ("2 Mês a mês", "Receitas Realizado 2027", 'CALCULATE ( [Realizado 2027], Itens[Tipo] = "Receita" )', MOEDA),
    ("2 Mês a mês", "Despesas Realizado 2027", 'CALCULATE ( [Realizado 2027], Itens[Tipo] = "Despesa" )', MOEDA),
    ("2 Mês a mês", "Despesas Realizado 2026", 'CALCULATE ( [Realizado 2026], Itens[Tipo] = "Despesa" )', MOEDA),
    ("2 Mês a mês", "Resultado Realizado 2027", "[Receitas Realizado 2027] - [Despesas Realizado 2027]", MOEDA),
    ("3 Atenção", "Projeção 2027", "VAR u = [Meses fechados] RETURN IF ( u > 0, DIVIDE ( [Realizado acumulado], u ) * 12 )", MOEDA),
    ("3 Atenção", "Diferença projeção x budget",
     'SUMX ( VALUES ( Itens[Tipo] ), VAR pr = [Projeção 2027] VAR b = [Budget 2027] RETURN IF ( NOT ISBLANK ( pr ), IF ( Itens[Tipo] = "Despesa", pr - b, b - pr ) ) )', MOEDA),
    ("3 Atenção", "Situação do período",
     'VAR u = [Meses fechados] RETURN IF ( u = 0, "Ainda sem realizado de 2027", "Realizado 2027 até " & LOOKUPVALUE ( Meses[MesNome], Meses[Mes], u ) )', None),
]


def medida(pasta, nome, dax, fmt):
    m = {"name": nome, "expression": dax, "displayFolder": pasta}
    if fmt: m["formatString"] = fmt
    return m


MESES_M = [
    "let",
    '    Nomes = {"Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"},',
    "    Fonte = Table.FromRecords(List.Transform({1..12}, each [Mes = _, MesNome = Nomes{_ - 1}, MesAbrev = Text.Start(Nomes{_ - 1}, 3)])),",
    '    Tipos = Table.TransformColumnTypes(Fonte, {{"Mes", Int64.Type}, {"MesNome", type text}, {"MesAbrev", type text}})',
    "in",
    "    Tipos",
]

modelo = {
    "name": NOME,
    "compatibilityLevel": 1567,
    "model": {
        "culture": "pt-BR",
        "dataAccessOptions": {"legacyRedirects": True, "returnErrorValuesAsNull": True},
        "defaultPowerBIDataSourceVersion": "powerBI_V3",
        "sourceQueryCulture": "pt-BR",
        "tables": [
            {"name": "Itens", "columns": ITENS_COLS,
             "partitions": [{"name": "Itens", "mode": "import", "source": {"type": "m", "expression": m_csv(
                 "itens.csv",
                 [("ItemID", "Int64.Type"), ("Entidade", "type text"), ("Tipo", "type text"), ("Grupo", "type text"), ("Item", "type text"),
                  ("OrdemGrupo", "Int64.Type"), ("OrdemItem", "Int64.Type"), ("Budget2027", "type number"), ("Budget2026", "type number"),
                  ("Realizado2026JanOut", "type number"), ("Situacao", "type text"), ("Premissa", "type text"), ("Contas", "type text")],
                 ["Budget2026", "Realizado2026JanOut"])}}]},
            {"name": "Mensal", "columns": MENSAL_COLS,
             "partitions": [{"name": "Mensal", "mode": "import", "source": {"type": "m", "expression": m_csv(
                 "mensal.csv",
                 [("ItemID", "Int64.Type"), ("Mes", "Int64.Type"), ("Previsto2027", "type number"), ("Realizado2027", "type number"), ("Realizado2026", "type number")],
                 ["Realizado2027", "Realizado2026"])}}]},
            {"name": "Meses", "columns": [col("Mes", "int64", oculto=True), col("MesNome", "string", sort="Mes"), col("MesAbrev", "string", sort="Mes")],
             "partitions": [{"name": "Meses", "mode": "import", "source": {"type": "m", "expression": MESES_M}}]},
            {"name": "Medidas", "columns": [{"name": "Medidas", "dataType": "string", "sourceColumn": "Medidas", "isHidden": True, "summarizeBy": "none"}],
             "partitions": [{"name": "Medidas", "mode": "import", "source": {"type": "m", "expression": ["let", "    Fonte = #table(type table [Medidas = text], {})", "in", "    Fonte"]}}],
             "measures": [medida(*x) for x in MEDIDAS]},
        ],
        "relationships": [
            {"name": gid("rel-item"), "fromTable": "Mensal", "fromColumn": "ItemID", "toTable": "Itens", "toColumn": "ItemID"},
            {"name": gid("rel-mes"), "fromTable": "Mensal", "fromColumn": "Mes", "toTable": "Meses", "toColumn": "Mes"},
        ],
        "expressions": [{
            "name": "PastaDados", "kind": "m",
            "expression": ['"' + PASTA_DADOS + '"' + ' meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'],
            "annotations": [{"name": "PBI_ResultType", "value": "Text"}],
        }],
        "annotations": [
            {"name": "__PBI_TimeIntelligenceEnabled", "value": "0"},
            {"name": "PBI_QueryOrder", "value": json.dumps(["PastaDados", "Itens", "Mensal", "Meses", "Medidas"])},
        ],
    },
}

escrever(f"{NOME}.SemanticModel/model.bim", modelo)
escrever(f"{NOME}.SemanticModel/definition.pbism", {"version": "1.0", "settings": {}})
escrever(f"{NOME}.SemanticModel/.platform", {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
    "metadata": {"type": "SemanticModel", "displayName": NOME}, "config": {"version": "2.0", "logicalId": gid("modelo")}})

# =====================================================================
# 2. Relatório (report.json)
# =====================================================================
ALIAS = {"Itens": "i", "Mensal": "m", "Meses": "e", "Medidas": "d"}
L = lambda v: {"expr": {"Literal": {"Value": v}}}
TXT = lambda s: L("'" + s.replace("'", "''") + "'")
COR = lambda c: {"solid": {"color": L("'" + c + "'")}}


def campo(ref):
    """'Medidas.Budget 2027' -> medida; 'Itens.Grupo' -> coluna"""
    ent, prop = ref.split(".", 1)
    expr = {"Expression": {"SourceRef": {"Source": ALIAS[ent]}}, "Property": prop}
    return ({"Measure": expr} if ent == "Medidas" else {"Column": expr}), ent


def visual(nome, tipo, x, y, w, h, papeis=None, objects=None, vc=None, ordem=None, filtros=None, z=0):
    papeis = papeis or {}
    entidades, select, proj = [], [], {}
    for papel, refs in papeis.items():
        proj[papel] = []
        for ref in refs:
            f, ent = campo(ref)
            if ent not in entidades: entidades.append(ent)
            if ref not in [s["Name"] for s in select]:
                select.append(dict(f, Name=ref))
            proj[papel].append({"queryRef": ref, **({"active": True} if papel in ("Category", "Rows") else {})})
    sv = {"visualType": tipo, "drillFilterOtherVisuals": True}
    if papeis:
        sv["projections"] = proj
        q = {"Version": 2, "From": [{"Name": ALIAS[e], "Entity": e, "Type": 0} for e in entidades], "Select": select}
        if ordem:
            ref, direcao = ordem
            f, ent = campo(ref)
            if ent not in entidades:
                q["From"].append({"Name": ALIAS[ent], "Entity": ent, "Type": 0})
            q["OrderBy"] = [{"Direction": direcao, "Expression": f}]
        sv["prototypeQuery"] = q
    if objects: sv["objects"] = objects
    if vc: sv["vcObjects"] = vc
    cfg = {"name": gid(nome)[:20].replace("-", ""), "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": z, "width": w, "height": h}}], "singleVisual": sv}
    return {"x": x, "y": y, "z": z, "width": w, "height": h, "config": json.dumps(cfg, ensure_ascii=False),
            "filters": json.dumps(filtros or [], ensure_ascii=False)}


def titulo(texto, tamanho=11):
    return {"title": [{"properties": {"show": L("true"), "text": TXT(texto), "fontColor": COR(MARINHO_ESC), "fontSize": L(f"{tamanho}D"), "bold": L("true")}}],
            "border": [{"properties": {"show": L("true"), "color": COR("#E1E5EA"), "radius": L("10D")}}],
            "background": [{"properties": {"show": L("true"), "color": COR("#FFFFFF"), "transparency": L("0D")}}]}


def texto(nome, x, y, w, h, linhas, fundo=None, z=1000):
    pars = [{"textRuns": [{"value": t, "textStyle": {"fontWeight": "bold" if b else "normal", "fontSize": f"{s}pt", "color": c, "fontFamily": "Segoe UI"}}]}
            for t, s, b, c in linhas]
    vc = {"background": [{"properties": {"show": L("true" if fundo else "false"), **({"color": COR(fundo), "transparency": L("0D")} if fundo else {})}}]}
    return visual(nome, "textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": pars}}]}, vc=vc, z=z)


def cabecalho(pagina, subtitulo):
    return [
        texto(pagina + "-cab", 0, 0, 1280, 70, [("Budget 2027 · " + pagina, 20, True, "#FFFFFF"), (subtitulo, 10, False, "#C8D6EA")], MARINHO_ESC),
        texto(pagina + "-ouro", 0, 70, 1280, 5, [(" ", 1, False, OURO)], OURO, z=1001),
    ]


def segmentacao(nome, ref, x, y, w, h, rotulo, lista=False, padrao=None):
    obj = {"data": [{"properties": {"mode": TXT("Basic" if lista else "Dropdown")}}],
           "header": [{"properties": {"show": L("true"), "text": TXT(rotulo), "fontColor": COR(MARINHO_ESC)}}]}
    if padrao:  # seleção única obrigatória, já com um valor escolhido
        ent, prop = ref.split(".", 1)
        obj["selection"] = [{"properties": {"strictSingleSelect": L("true")}}]
        obj["general"] = [{"properties": {"filter": {"filter": {
            "Version": 2, "From": [{"Name": ALIAS[ent], "Entity": ent, "Type": 0}],
            "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": ALIAS[ent]}}, "Property": prop}}],
                                            "Values": [[{"Literal": {"Value": f"'{padrao}'"}}]]}}}]}}}}]
    if lista:
        obj["general"] = [{"properties": {"orientation": L("1D")}}]
        obj["items"] = [{"properties": {"fontColor": COR(MARINHO_ESC)}}]
    return visual(nome, "slicer", x, y, w, h, {"Values": [ref]}, objects=obj,
                  vc={"background": [{"properties": {"show": L("true"), "color": COR("#FFFFFF"), "transparency": L("0D")}}],
                      "border": [{"properties": {"show": L("true"), "color": COR("#E1E5EA"), "radius": L("10D")}}]}, z=2000)


def cartao(nome, ref, x, y, w, h, rotulo, destaque=False):
    vc = titulo(rotulo, 10)
    if destaque:
        vc["background"] = [{"properties": {"show": L("true"), "color": COR(MARINHO), "transparency": L("0D")}}]
        vc["title"][0]["properties"]["fontColor"] = COR(OURO)
    obj = {"labels": [{"properties": {"color": COR("#FFFFFF" if destaque else MARINHO_ESC), "fontSize": L("20D"), "labelDisplayUnits": L("1D")}}],
           "categoryLabels": [{"properties": {"show": L("false")}}]}
    return visual(nome, "card", x, y, w, h, {"Values": [ref]}, objects=obj, vc=vc)


def filtro_tipo(tipo):
    return [{"name": gid("f-" + tipo)[:20].replace("-", ""),
             "expression": {"Column": {"Expression": {"SourceRef": {"Entity": "Itens"}}, "Property": "Tipo"}},
             "filter": {"Version": 2, "From": [{"Name": "i", "Entity": "Itens", "Type": 0}],
                        "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "i"}}, "Property": "Tipo"}}],
                                                        "Values": [[{"Literal": {"Value": f"'{tipo}'"}}]]}}}]},
             "type": "Categorical", "howCreated": 1, "isHiddenInViewMode": True}]


def colunas(nome, refs, x, y, w, h, rotulo, cat="Meses.MesAbrev", tipo="clusteredColumnChart", ordem=None):
    return visual(nome, tipo, x, y, w, h, {"Category": [cat], "Y": refs}, ordem=ordem or (cat, 1),
                  objects={"legend": [{"properties": {"show": L("true"), "position": TXT("Top")}}],
                           "labels": [{"properties": {"show": L("false")}}]},
                  vc=titulo(rotulo))


def matriz(nome, linhas, valores, x, y, w, h, rotulo):
    return visual(nome, "pivotTable", x, y, w, h, {"Rows": linhas, "Values": valores}, ordem=(linhas[0], 1),
                  objects={"columnHeaders": [{"properties": {"fontColor": COR("#FFFFFF"), "backColor": COR(MARINHO), "bold": L("true")}}],
                           "rowHeaders": [{"properties": {"fontColor": COR(MARINHO_ESC)}}],
                           "subTotals": [{"properties": {"rowSubtotals": L("true")}}]},
                  vc=titulo(rotulo))


def pagina(nome, visuais, filtros=None):
    cfg = {"objects": {"background": [{"properties": {"color": COR(FUNDO), "transparency": L("0D")}}]}}
    return {"name": "Pagina" + gid(nome)[:12].replace("-", ""), "displayName": nome, "displayOption": 1, "height": 720, "width": 1280,
            "config": json.dumps(cfg), "filters": json.dumps(filtros or [], ensure_ascii=False), "visualContainers": visuais}


def pagina_tipo(tipo, plural):
    p = plural.lower()
    return pagina(plural, cabecalho(plural, f"Previsto × realizado 2027, mês a mês · comparação com o realizado de 2026") + [
        segmentacao(p + "-ent", "Itens.Entidade", 24, 88, 200, 62, "Entidade"),
        segmentacao(p + "-mes", "Meses.MesAbrev", 236, 88, 520, 62, "Meses", lista=True),
        cartao(p + "-c0", "Medidas.Situação do período", 768, 88, 488, 62, "Período"),
        cartao(p + "-c1", "Medidas.Budget 2027", 24, 162, 240, 92, "Budget 2027 (ano)"),
        cartao(p + "-c2", "Medidas.Previsto acumulado", 276, 162, 240, 92, "Previsto acumulado"),
        cartao(p + "-c3", "Medidas.Realizado acumulado", 528, 162, 240, 92, "Realizado acumulado"),
        cartao(p + "-c4", "Medidas.Saldo acumulado", 780, 162, 240, 92, "Saldo (+ favorável)", destaque=True),
        cartao(p + "-c5", "Medidas.% Execução", 1032, 162, 224, 92, "% de execução"),
        colunas(p + "-g", ["Medidas.Previsto 2027", "Medidas.Realizado 2027", "Medidas.Realizado 2026"], 24, 266, 560, 434, f"{plural} por mês"),
        matriz(p + "-t", ["Itens.Grupo", "Itens.Item"],
               ["Medidas.Budget 2027", "Medidas.Previsto acumulado", "Medidas.Realizado acumulado", "Medidas.Saldo acumulado", "Medidas.% Execução"],
               596, 266, 660, 434, f"{plural} por grupo e item"),
    ], filtro_tipo(tipo))


paginas = [
    pagina("Resumo", cabecalho("Resumo", "Associação Volvo · Club e Sociedade · orçamento aprovado e acompanhamento do realizado") + [
        segmentacao("r-ent", "Itens.Entidade", 24, 88, 220, 62, "Entidade"),
        cartao("r-c0", "Medidas.Situação do período", 256, 88, 500, 62, "Período"),
        cartao("r-c1", "Medidas.Receitas Budget 2027", 24, 162, 196, 92, "Receitas · budget"),
        cartao("r-c2", "Medidas.Despesas Budget 2027", 232, 162, 196, 92, "Despesas · budget"),
        cartao("r-c3", "Medidas.Resultado Budget 2027", 440, 162, 196, 92, "Resultado · budget", destaque=True),
        cartao("r-c4", "Medidas.Receitas Realizado 2027", 648, 162, 196, 92, "Receitas · realizado"),
        cartao("r-c5", "Medidas.Despesas Realizado 2027", 856, 162, 196, 92, "Despesas · realizado"),
        cartao("r-c6", "Medidas.Resultado Realizado 2027", 1064, 162, 192, 92, "Resultado · realizado", destaque=True),
        colunas("r-g1", ["Medidas.Despesas Previsto 2027", "Medidas.Despesas Realizado 2027", "Medidas.Despesas Realizado 2026"], 24, 266, 760, 434,
                "Despesas por mês: previsto 2027 × realizado 2027 × realizado 2026"),
        colunas("r-g2", ["Medidas.Receitas Budget 2027", "Medidas.Despesas Budget 2027"], 796, 266, 460, 434,
                "Budget 2027 por entidade", cat="Itens.Entidade", ordem=("Itens.Entidade", 1)),
    ]),
    pagina_tipo("Receita", "Receitas"),
    pagina_tipo("Despesa", "Despesas"),
    pagina("Budget 2027 x 2026", cabecalho("Budget 2027 × 2026", "Comparação do orçamento aprovado com o Budget 2026 e com o realizado de 2026 (jan–out)") + [
        segmentacao("b-ent", "Itens.Entidade", 24, 88, 220, 62, "Entidade"),
        segmentacao("b-tipo", "Itens.Tipo", 256, 88, 220, 62, "Receitas ou despesas", padrao="Despesa"),
        cartao("b-c1", "Medidas.Budget 2026", 488, 88, 250, 62, "Budget 2026"),
        cartao("b-c2", "Medidas.Budget 2027", 750, 88, 250, 62, "Budget 2027"),
        cartao("b-c3", "Medidas.Variação vs 2026", 1012, 88, 244, 62, "Variação", destaque=True),
        colunas("b-g", ["Medidas.Budget 2026", "Medidas.Budget 2027"], 24, 162, 520, 538, "Budget por grupo",
                cat="Itens.Grupo", tipo="clusteredBarChart", ordem=("Itens.Grupo", 1)),
        matriz("b-t", ["Itens.Grupo", "Itens.Item"],
               ["Medidas.Budget 2026", "Medidas.Realizado 2026 jan-out", "Medidas.Budget 2027", "Medidas.Variação vs 2026", "Medidas.Variação % vs 2026"],
               556, 162, 700, 538, "Detalhe por item"),
    ]),
    pagina("Pontos de atenção", cabecalho("Pontos de atenção", "Itens cuja projeção, no ritmo dos meses fechados, passa do budget anual (despesas) ou fica abaixo do previsto (receitas)") + [
        segmentacao("a-ent", "Itens.Entidade", 24, 88, 220, 62, "Entidade"),
        cartao("a-c0", "Medidas.Situação do período", 256, 88, 500, 62, "Período"),
        texto("a-nota", 768, 88, 488, 62, [("Projeção = realizado acumulado ÷ meses fechados × 12.", 9, False, MARINHO_ESC),
                                           ("Itens sazonais (13º, PPR, colônia de férias, repasses) podem distorcer.", 9, False, "#5D6476")], "#FFFFFF"),
        visual("a-t", "tableEx", 24, 162, 1232, 538,
               {"Values": ["Itens.Tipo", "Itens.Entidade", "Itens.Grupo", "Itens.Item", "Medidas.Budget 2027", "Medidas.Realizado acumulado",
                           "Medidas.% do Budget anual", "Medidas.Projeção 2027", "Medidas.Diferença projeção x budget"]},
               ordem=("Medidas.Diferença projeção x budget", 2),
               objects={"columnHeaders": [{"properties": {"fontColor": COR("#FFFFFF"), "backColor": COR(MARINHO), "bold": L("true")}}]},
               vc=titulo("Itens em risco (aparecem quando houver realizado de 2027)"),
               filtros=[{"name": "fRisco2000", "expression": {"Measure": {"Expression": {"SourceRef": {"Entity": "Medidas"}}, "Property": "Diferença projeção x budget"}},
                         "filter": {"Version": 2, "From": [{"Name": "d", "Entity": "Medidas", "Type": 0}],
                                    "Where": [{"Condition": {"Comparison": {"ComparisonKind": 1,
                                                                            "Left": {"Measure": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": "Diferença projeção x budget"}},
                                                                            "Right": {"Literal": {"Value": "2000D"}}}}}]},
                         "type": "Advanced", "howCreated": 1}]),
    ]),
]

TEMA = "Budget2027Tema.json"
relatorio = {
    "config": json.dumps({
        "version": "5.43",
        "themeCollection": {"customTheme": {"name": TEMA, "version": "5.43", "type": 1}},
        "activeSectionIndex": 0, "defaultDrillFilterOtherVisuals": True, "linguisticSchemaSyncVersion": 0,
        "settings": {"useNewFilterPaneExperience": True, "allowChangeFilterTypes": True, "useStylableVisualContainerHeader": True, "exportDataMode": 1},
    }),
    "layoutOptimization": 0,
    "resourcePackages": [{"resourcePackage": {"name": "RegisteredResources", "type": 1, "disabled": False,
                                              "items": [{"type": 202, "path": TEMA, "name": TEMA}]}}],
    "sections": paginas,
}
tema = {
    "name": "Budget 2027 · azul-marinho",
    "dataColors": [MARINHO, AZUL_CLARO, OURO, "#7F97B8", "#2A7D5F", "#C8553D", MARINHO_MED, "#5D6476"],
    "background": "#FFFFFF", "foreground": "#1C1F2B", "tableAccent": MARINHO,
    "good": "#2A7D5F", "bad": "#C8553D", "neutral": OURO,
    "textClasses": {
        "label": {"fontFace": "Segoe UI", "color": "#1C1F2B"},
        "title": {"fontFace": "Segoe UI Semibold", "color": MARINHO_ESC},
        "callout": {"fontFace": "Segoe UI Semibold", "color": MARINHO_ESC},
    },
}

escrever(f"{NOME}.Report/report.json", relatorio)
escrever(f"{NOME}.Report/StaticResources/RegisteredResources/{TEMA}", tema)
escrever(f"{NOME}.Report/definition.pbir", {"version": "4.0", "datasetReference": {"byPath": {"path": f"../{NOME}.SemanticModel"}}})
escrever(f"{NOME}.Report/.platform", {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
    "metadata": {"type": "Report", "displayName": NOME}, "config": {"version": "2.0", "logicalId": gid("relatorio")}})
escrever(f"{NOME}.pbip", {"version": "1.0", "artifacts": [{"report": {"path": f"{NOME}.Report"}}], "settings": {"enableAutoRecovery": True}})
escrever(".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
print("ok ->", PBI / f"{NOME}.pbip")
