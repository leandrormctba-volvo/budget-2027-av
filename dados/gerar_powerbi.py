"""Gera as tabelas do Power BI (pasta powerbi/dados) para acompanhar o Budget 2027 mês a mês.

Uso:
    python dados/gerar_powerbi.py "<Bundget/assets/data.js>" ["<Painel Gerencial 2027.xlsx>"]

- itens.csv   : um item do budget por linha (Club e Sociedade), com Budget 2027, Budget 2026 e realizado 2026.
- mensal.csv  : item × mês, com Previsto 2027, Realizado 2027 e Realizado 2026.

Enquanto o Painel Gerencial 2027 não existir, o previsto mensal de 2027 é o budget anual ÷ 12
e o realizado 2027 fica em branco. Quando o painel existir, rode de novo passando o arquivo:
o previsto e o realizado de cada mês passam a vir do painel (contas somadas por item).
Depois é só clicar em "Atualizar" no Power BI.
"""
import csv, json, re, sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
SAIDA = RAIZ / "powerbi" / "dados"
d26path = sys.argv[1]
painel27 = sys.argv[2] if len(sys.argv) > 2 else None


def ler_js(path, var):
    t = open(path, encoding="utf-8-sig").read()
    t = t[t.index("=") + 1:].strip().rstrip(";")
    return json.loads(t)


def contas_do_painel(linhas):
    """Recebe as linhas do Painel Gerencial (lista de listas) e devolve {conta: (previsto[12], realizado[12])}
    só para as contas-folha (as que não têm subcontas), para não somar duas vezes."""
    contas = {}
    for v in linhas:
        m = re.match(r"^([\d.]+)\s*-\s*(.*)$", str(v[0] or "").strip())
        if not m:
            continue
        p = [float(v[1 + 3 * i] or 0) for i in range(12)]
        r = [float(v[2 + 3 * i] or 0) for i in range(12)]
        contas[m.group(1)] = (p, r, m.group(2).strip())
    folhas = {c: x for c, x in contas.items() if not any(o.startswith(c + ".") for o in contas)}
    return folhas


# ---------- dados ----------
B27 = ler_js(RAIZ / "assets" / "data.js", "BUDGET27")
raw26 = ler_js(d26path, "BUDGET_RAW")
raw26 = [r["value"] if isinstance(r, dict) else r for r in raw26]
C26 = contas_do_painel(raw26[2:])

C27 = {}
if painel27:
    import openpyxl
    ws = openpyxl.load_workbook(painel27, data_only=True).worksheets[0]
    C27 = contas_do_painel([[c.value for c in row] for row in ws.iter_rows()])
    print("Painel 2027:", len(C27), "contas")

# ---------- itens ----------
itens, mensal = [], []
ordem_grupo = {}  # mesma ordem para grupos de mesmo nome (Club e Sociedade), exigido pela classificação do Power BI
usadas27 = set()
iid = 0
for og, g in enumerate(B27["grupos"], 1):
    for oi, it in enumerate(g["itens"], 1):
        iid += 1
        tipo = "Receita" if g["tipo"] == "rec" else "Despesa"
        contas = it.get("contas") or []
        itens.append(dict(
            ItemID=iid, Entidade="Club" if g["ent"] == "club" else "Sociedade", Tipo=tipo,
            Grupo=g["nome"], Item=it["nome"], OrdemGrupo=ordem_grupo.setdefault(g["nome"], len(ordem_grupo) + 1), OrdemItem=oi,
            Budget2027=it["v27"], Budget2026=("" if it["p26"] is None and not it.get("novo") else (it["p26"] or 0)),
            Realizado2026JanOut=("" if it["r26"] is None else it["r26"]),
            Situacao="Linha nova em 2027" if it.get("novo") else "Sem valor em 2027" if it.get("sem27") else "",
            Premissa=it.get("premissa") or "", Contas=", ".join(contas)))
        tem27 = [c for c in contas if c in C27]
        usadas27.update(tem27)
        for m in range(12):
            prev = sum(C27[c][0][m] for c in tem27) if C27 and contas else it["v27"] / 12
            real = sum(C27[c][1][m] for c in tem27) if tem27 else None
            r26 = sum(C26[c][1][m] for c in contas if c in C26) if contas else None
            mensal.append(dict(ItemID=iid, Mes=m + 1, Previsto2027=round(prev, 2),
                               Realizado2027="" if real is None else round(real, 2),
                               Realizado2026="" if r26 is None else round(r26, 2)))

# contas do painel 2027 que não estão ligadas a nenhum item do budget
for tipo, nome, filtro in (("Receita", "Outras receitas não orçadas", "1."), ("Despesa", "Outras despesas não orçadas", "")):
    iid += 1
    extras = [c for c in C27 if c not in usadas27 and (c.startswith("1.") if tipo == "Receita" else not c.startswith("1."))]
    itens.append(dict(ItemID=iid, Entidade="Club", Tipo=tipo, Grupo="Não orçado", Item=nome, OrdemGrupo=999, OrdemItem=1,
                      Budget2027=0, Budget2026="", Realizado2026JanOut="", Situacao="Contas do painel sem linha no budget",
                      Premissa="", Contas=", ".join(extras)))
    for m in range(12):
        real = sum(C27[c][1][m] for c in extras) if C27 else None
        prev = sum(C27[c][0][m] for c in extras) if C27 else 0
        mensal.append(dict(ItemID=iid, Mes=m + 1, Previsto2027=round(prev, 2),
                           Realizado2027="" if not C27 else round(real, 2), Realizado2026=""))

SAIDA.mkdir(parents=True, exist_ok=True)
for nome, linhas in (("itens.csv", itens), ("mensal.csv", mensal)):
    with open(SAIDA / nome, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(linhas[0].keys()), delimiter=";")
        w.writeheader()
        w.writerows(linhas)

tot = lambda t, k: round(sum(float(i[k] or 0) for i in itens if i["Tipo"] == t), 2)
print("Itens:", len(itens), "| linhas mensais:", len(mensal))
print("Budget 2027 receitas/despesas:", tot("Receita", "Budget2027"), tot("Despesa", "Budget2027"))
print("Previsto mensal somado (despesas):", round(sum(m["Previsto2027"] for m in mensal if itens[m["ItemID"] - 1]["Tipo"] == "Despesa"), 2))
print("ok ->", SAIDA)
