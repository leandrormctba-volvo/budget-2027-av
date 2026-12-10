"""Gera assets/data.js a partir da prévia do Budget 2027 (xlsx) e do Budget 2026 (data.js do projeto Bundget).

Uso:
    python dados/gerar_dados.py "<previa Budget 2027.xlsx>" "<Bundget/assets/data.js>"

Quando a planilha mudar (nova versão da prévia), é só rodar de novo.
Se uma linha nova for incluída na planilha, adicione-a nas listas abaixo.
"""
import json, re, sys
from pathlib import Path

import openpyxl

xlsx, d26path = sys.argv[1], sys.argv[2]
OUT = Path(__file__).resolve().parent.parent / "assets" / "data.js"
MESES_FECHADOS_2026 = 10  # realizado 2026 considerado: janeiro a outubro (meses fechados)

# ---------- Budget 2026 (Painel Gerencial) ----------
t = open(d26path, encoding="utf-8-sig").read()
raw = json.loads(t[t.index("["):].rstrip().rstrip(";"))
B26 = {}
for r in raw[2:]:
    v = r["value"] if isinstance(r, dict) else r
    m = re.match(r"^([\d.]+)\s*-\s*(.*)$", str(v[0]).strip())
    if not m:
        continue
    B26[m.group(1)] = dict(
        nome=m.group(2).strip(),
        p=v[37] or 0,
        r=sum((v[2 + 3 * i] or 0) for i in range(MESES_FECHADOS_2026)),
    )

usados = set()  # contas 2026 já ligadas a alguma linha de 2027


def base(cods):
    p = r = 0
    for c in cods:
        usados.add(c)
        p += B26[c]["p"]
        r += B26[c]["r"]
    return round(p, 2), round(r, 2)


# ---------- Prévia 2027 ----------
ws = openpyxl.load_workbook(xlsx, data_only=True).worksheets[0]

# Correções informadas pela gestão (a planilha ainda traz o valor antigo)
CORRECOES = {
    "E30": 135000,  # PPR da Sociedade: o correto é R$ 135 mil (a planilha traz R$ 1.350.000)
}
# Contas de 2026 que não entram na comparação
IGNORAR_2026 = {
    # Em 2026 "Eventos comemorativos" englobava Dia da Mulher, Páscoa, Dia das Mães e Dia dos Pais.
    # Em 2027 cada evento tem o seu próprio budget, então essa conta deixou de existir.
    "2.5.7",
}
bruto = lambda c: ws[c].value or 0
val = lambda c: CORRECOES.get(c, bruto(c))
ajuste = lambda col: sum(v - bruto(c) for c, v in CORRECOES.items() if c.startswith(col))
nome = lambda c: str(ws[c].value).strip()

# grupo: (nome, [(célula nome, célula valor, códigos 2026 equivalentes, premissa)], [códigos 2026 sem linha em 2027])
CLUB_REC = [
    ("Contribuições Mantenedoras", [("B7", "C7", ["1.1.1", "1.1.2", "1.1.3", "1.1.4", "1.1.5", "1.1.6", "1.1.7"], "4.400 associados × R$ 63,50 × 12 meses")]),
    ("Contribuições Associados", [
        ("B9", "C9", ["1.2.1"], "Mesmo valor da contribuição das empresas mantenedoras (4.400 × R$ 63,50 × 12 meses)"),
        ("B10", "C10", ["1.2.2"], "120 sócios ouro × R$ 63,00 × 12 meses"),
    ]),
    ("Locações", [("B12", "C12", ["1.4.1"], None), ("B13", "C13", ["1.4.2"], None), ("B14", "C14", [], None), ("B15", "C15", ["1.4.4"], None)]),
    ("Repasse Volvo do Brasil (VDB)", [("B16", "C16", ["1.6.1"], "Em 2026: “Repasse Volvo do Brasil”")]),
]


def linhas(pares):
    return [(f"B{n}", f"C{n}", c, prem) for n, c, prem in pares]


CLUB_DESP = [
    ("Despesas com Pessoal", linhas([
        (19, ["2.1.1", "2.1.3"], "Em 2026: pagamento de salário + adiantamento"), (20, ["2.1.5", "2.1.6"], None), (21, ["2.1.9"], None),
        (23, ["2.1.11"], None), (24, ["2.1.13"], None), (25, ["2.1.17"], None), (26, ["2.1.23"], None), (27, ["2.1.25"], None),
        (28, ["2.1.21"], None), (29, ["2.1.27"], None), (30, ["2.1.31"], None), (31, ["2.1.35"], None)]),
     ["2.1.19", "2.1.20", "2.1.29", "2.1.30", "2.1.33"]),
    ("Despesas com Ocupação", linhas([
        (33, ["2.2.9"], None), (34, ["2.2.1"], None), (35, ["2.2.10"], None), (36, ["2.2.28"], None), (37, ["2.2.8"], None),
        (38, ["2.2.14"], None), (39, ["2.2.11"], None), (40, ["2.2.12"], None), (41, ["2.2.7"], None), (42, ["2.2.3"], None),
        (43, ["2.2.4"], None), (44, ["2.2.5"], None), (45, ["2.2.6"], None), (46, ["2.2.13"], None), (47, ["2.2.2"], None)]),
     ["2.12.2"]),
    ("Despesas Operacionais", linhas([
        (49, ["2.4.3"], None), (50, ["2.4.27"], None), (51, ["2.4.1"], None), (52, ["2.4.4"], None), (53, ["2.4.2"], None),
        (54, ["2.4.35"], None), (55, ["2.4.5"], None), (56, ["2.4.19"], None), (57, ["2.4.6"], None), (58, ["2.4.7"], None),
        (59, ["2.4.72"], None), (60, ["2.4.8"], None), (61, ["2.4.9"], None), (62, ["2.7.1"], "Em 2026: “Pescaria” (contas transitórias)"),
        (63, ["2.4.10"], None), (64, ["2.4.11"], None), (65, ["2.4.13"], None), (66, ["2.4.20"], None), (67, ["2.4.12"], None),
        (68, ["2.4.14"], None), (69, ["2.4.16"], None), (70, ["2.4.17"], None), (71, ["2.4.18"], None), (72, ["2.4.21"], None),
        (73, ["2.4.22"], None), (74, ["2.4.74"], "Em 2026: “Controle de Reservas Corporativas”"), (75, ["2.4.29"], None),
        (76, ["2.4.24"], None), (77, ["2.4.78"], None), (78, ["2.4.23"], None), (79, ["2.4.25"], None), (80, ["2.4.26"], None)]),
     ["2.4.75", "2.4.30", "2.4.36", "2.4.79", "2.11.4"]),
    ("Eventos Sociais", linhas([
        (82, ["2.5.10"], None), (83, ["2.5.1"], None), (84, ["2.5.2"], None), (85, ["2.5.5"], None), (86, ["2.5.6"], None),
        (87, ["2.5.14"], None), (88, ["2.5.15"], None), (89, ["2.5.13"], None), (90, ["2.5.12"], None), (91, [], None),
        (92, ["2.5.16"], "Em 2026: “Eventos Especiais”"), (93, ["2.5.3", "2.5.4"], "Em 2026: Festa Julina + Festa das Crianças"),
        (94, ["2.5.8"], None)]),
     ["2.5.9"]),
    ("Eventos Esportivos", linhas([
        (96, ["2.6.4"], None), (97, ["2.6.5"], None), (98, ["2.6.11"], None), (99, ["2.6.13"], None), (100, ["2.6.9"], None),
        (101, ["2.6.2"], None), (102, ["2.6.1"], None), (103, ["2.6.3"], None),
        (104, ["2.6.8"], "Em 2026 a linha equivalente era “SESI” (correspondência aproximada)"), (105, ["2.6.7"], None)]),
     ["2.6.10", "2.6.6"]),
    ("Despesas Tributárias", linhas([(107, ["2.9.1"], None), (108, ["2.9.2"], None)]), []),
    ("Despesas Financeiras", linhas([(110, ["2.10.1"], None), (111, ["2.10.2"], None), (112, ["2.10.3"], None),
                                     (114, ["2.10.11"], None), (115, ["2.10.7"], None)]), []),
    ("Despesas Extraordinárias", linhas([(117, ["6.1"], None)]), []),
]
SOC_REC = [("Contribuição Volvo", [("D7", "E7", [], "Contribuição da Volvo para a Sociedade (conta 11410)")], [])]
SOC_DESP = [
    ("Despesas com Pessoal", [(f"D{i}", f"E{i}", [], None) for i in range(19, 32) if i != 22], []),
    ("Projetos e Manutenção Ambiental", [(f"D{i}", f"E{i}", [], None) for i in range(33, 37)], []),
]

CORRIGE = {
    "Ccontribuição Volvo 11410": "Contribuição Volvo",
    "Mantenção trilha": "Manutenção trilha",
    "Manutencões e pequenas obras": "Manutenções e pequenas obras",
    "Contribuição Empresas Mantenedoras": "Contribuição empresas mantenedoras",
    "Contribuições Associados": "Contribuições associados",
    "Contribuições Sócios Ouro": "Contribuições sócios ouro",
    "VDB": "Repasse Volvo do Brasil (VDB)",
    "Lixo": "Coleta de lixo",
    "Agua": "Água",
    "Gas": "Gás",
    "Salarios e ordenados": "Salários e ordenados",
    "13 salario": "13º salário",
    "Assistencia medica e odontologica": "Assistência médica e odontológica",
    "30% Ferias": "Férias (1/3 constitucional)",
    "Pis s/ folha de pagto": "PIS s/ folha de pagamento",
    "Vikingprev": "VikingPrev",
    "Transporte funcionário": "Transporte de funcionários",
    "Biologo": "Biólogo",
    "Limpeza de caixa de água e controle de pragas": "Limpeza de caixa d’água e controle de pragas",
    "Manutenção de veiculos": "Manutenção de veículos",
    "Academia/ginastica": "Academia/ginástica",
    "Assinatura de tv": "Assinatura de TV",
    "Cartorio": "Cartório",
    "Clube gazeta": "Clube Gazeta",
    "Combustiveis/lubrificantes": "Combustíveis/lubrificantes",
    "Copa, cozinha e gen. aliment.": "Copa, cozinha e gêneros alimentícios",
    "controle de pesca": "Controle de pesca",
    "controle de eventos-churrasqueiras": "Controle de eventos - churrasqueiras",
    "monitoramento-Cameras GPS": "Monitoramento - câmeras e GPS",
    "portaria e vigilancia": "Portaria e vigilância",
    "Colonia de ferias": "Colônia de férias",
    "encontro de carros antigos": "Encontro de carros antigos",
    "evento extra": "Evento extra",
    "Escolinha de futebol professor/ torneios": "Escolinha de futebol (professor/torneios)",
    "Monitores Lazer e Emirena": "Monitores de lazer e Emirena",
    "Locação salao de festa - func.": "Locação salão de festas (funcionários)",
}


def limpa(s):
    s = re.sub(r"\s+", " ", s).strip()
    s = CORRIGE.get(s, s)
    return s[0].upper() + s[1:]


def montar(ent, tipo, defs):
    grupos = []
    for gnome, itens, extras in defs:
        lst = []
        for cn, cv, cods, prem in itens:
            p, r = base(cods) if cods else (None, None)
            v = val(cv)
            if not v and not p and not r:
                continue
            lst.append(dict(nome=limpa(nome(cn)), v27=v, p26=p, r26=r, premissa=prem,
                            novo=(ent == "club" and not cods), contas=cods))
        for c in extras:
            p, r = base([c])
            if p or r:
                lst.append(dict(nome=B26[c]["nome"], v27=0, p26=p, r26=r, premissa=None, sem27=True, contas=[c]))
        grupos.append(dict(ent=ent, tipo=tipo, nome=gnome, itens=lst))
    return grupos


G = montar("club", "rec", [(g[0], g[1], []) for g in CLUB_REC]) + montar("club", "desp", CLUB_DESP) \
    + montar("soc", "rec", SOC_REC) + montar("soc", "desp", SOC_DESP)

# receitas de 2026 que não têm linha na prévia 2027
outras = [c for c in B26 if c.startswith("1.") and c.count(".") == 2 and c not in usados and (B26[c]["p"] or B26[c]["r"])]
if outras:
    G.insert(4, dict(ent="club", tipo="rec", nome="Outras receitas", itens=[
        dict(nome=B26[c]["nome"], v27=0, p26=round(B26[c]["p"], 2), r26=round(B26[c]["r"], 2), premissa=None, sem27=True, contas=[c])
        for c in outras]))
    usados.update(outras)

usados.update(IGNORAR_2026)

# ---------- conferências ----------
folhas = [c for c in B26 if (c.count(".") == 2 or c == "6.1") and (B26[c]["p"] or B26[c]["r"]) and c not in usados]
print("Itens de 2026 sem destino:", folhas or "nenhum")


def tot(ent, tipo, k="v27"):
    return round(sum((i[k] or 0) for g in G if g["ent"] == ent and g["tipo"] == tipo for i in g["itens"]), 2)


print("Club receita", tot("club", "rec"), "planilha", val("C6"))
print("Club despesa", tot("club", "desp"), "planilha", val("C17"))
print("Sociedade receita", tot("soc", "rec"), "planilha", val("E6"))
print("Sociedade despesa", tot("soc", "desp"), "planilha", val("E17"))
print("2026 previsto rec/desp", tot("club", "rec", "p26"), tot("club", "desp", "p26"))
print("2026 realizado jan-out rec/desp", tot("club", "rec", "r26"), tot("club", "desp", "r26"))
print("Correções aplicadas:", CORRECOES)
assert tot("club", "rec") == bruto("C6") and tot("club", "desp") == bruto("C17") + ajuste("C")
assert tot("soc", "rec") == bruto("E6") and tot("soc", "desp") == bruto("E17") + ajuste("E")

js = "/* Gerado por dados/gerar_dados.py — não editar à mão */\nwindow.BUDGET27 = " + json.dumps(
    dict(mesesFechados2026=MESES_FECHADOS_2026, grupos=G), ensure_ascii=False, indent=1) + ";\n"
OUT.write_text(js, encoding="utf-8")
print("ok ->", OUT)
