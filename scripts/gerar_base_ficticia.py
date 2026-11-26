"""
Gera uma base FICTÍCIA (BASE_CONSOLIDADA_EXEMPLO.xlsx) com as mesmas colunas da base real,
para testar o relatório sem expor dados de nenhuma empresa.

Tudo aqui é inventado: clientes, fornecedores, valores, pesos e datas.
As cidades são cidades brasileiras reais só para o mapa ficar com cara de verdade.

Uso:  python scripts/gerar_base_ficticia.py   (gera dados_exemplo/BASE_CONSOLIDADA_EXEMPLO.xlsx)
"""
import os
from datetime import date, timedelta
import numpy as np
import pandas as pd

CIDADES = [  # (cidade, UF)
    ("SÃO PAULO", "SP"), ("CAMPINAS", "SP"), ("RIBEIRÃO PRETO", "SP"), ("SOROCABA", "SP"), ("SANTOS", "SP"),
    ("CURITIBA", "PR"), ("LONDRINA", "PR"), ("MARINGÁ", "PR"), ("PONTA GROSSA", "PR"), ("CASCAVEL", "PR"),
    ("BELO HORIZONTE", "MG"), ("UBERLÂNDIA", "MG"), ("UBERABA", "MG"), ("CONTAGEM", "MG"),
    ("GOIÂNIA", "GO"), ("RIO VERDE", "GO"), ("ANÁPOLIS", "GO"), ("CUIABÁ", "MT"), ("RONDONÓPOLIS", "MT"),
    ("SINOP", "MT"), ("CAMPO GRANDE", "MS"), ("DOURADOS", "MS"), ("PORTO ALEGRE", "RS"), ("PASSO FUNDO", "RS"),
    ("JOINVILLE", "SC"), ("CHAPECÓ", "SC"), ("RIO DE JANEIRO", "RJ"), ("SALVADOR", "BA"),
    ("LUÍS EDUARDO MAGALHÃES", "BA"), ("RECIFE", "PE"),
]

# Cliente (como vem no sistema, com variações de nome) -> quantas unidades e quantas operações
CLIENTES = {
    "CLIENTE ALFA":                (24, 2600),
    "CLIENTE ALFA - COMODITIES #": (6, 500),    # é juntado com "CLIENTE ALFA" no relatório
    "CLIENTE BETA #":              (8, 900),
    "CLIENTE GAMA":                (3, 250),
    "":                            (2, 40),      # linhas sem grupo (ficam fora: SEM GRUPO DEFINIDO)
}

CLASSIFICACOES = [  # (texto da CLASSIFICACAO, probabilidade)
    ("FRACIONADO", 0.42), ("LOTAÇÃO TRUCK", 0.15), ("LOTAÇÃO CARRETA", 0.12), ("LOTAÇÃO BITREM", 0.04),
    ("URGENTE TOCO", 0.05), ("URGENTE 3/4", 0.03), ("CTE COMPLEMENTAR", 0.03), ("SPOT EXCL VUC HR", 0.02),
    ("EXCEDENTE PRANCHA", 0.03), ("MOTORISTA FROTA PROPRIA", 0.03), ("", 0.04), ("SPOT FRACIONADO", 0.04),
]

FATOR_FRETE = {"FRACIONADO": 1.0, "LOTAÇÃO": 3.5, "URGENTE": 2.2, "CTE": 0.3, "SPOT": 1.5, "EXCEDENTE": 4.0, "MOTORISTA": 1.2}


def gerar_base(arquivo="BASE_CONSOLIDADA_EXEMPLO.xlsx", meses=6, semente=42):
    rng = np.random.default_rng(semente)
    hoje = date.today()
    fim = hoje.replace(day=1) - timedelta(days=1)                    # último dia do mês passado
    ini = fim.replace(day=1)
    for _ in range(meses - 1):
        ini = (ini - timedelta(days=1)).replace(day=1)
    dias = [ini + timedelta(days=i) for i in range((fim - ini).days + 1)]
    dias_uteis = [d for d in dias if d.weekday() < 5]

    fornecedores = [(f"FORNECEDOR {i:02d} LTDA", *CIDADES[rng.integers(len(CIDADES))]) for i in range(1, 41)]
    pesos_forn = rng.pareto(2.2, len(fornecedores)) + 0.3
    pesos_forn /= pesos_forn.sum()
    nomes_cl, prob_cl = zip(*CLASSIFICACOES)
    prob_cl = np.array(prob_cl) / sum(prob_cl)

    linhas, cte = [], 100000
    for cliente, (n_unid, n_ops) in CLIENTES.items():
        idx = rng.choice(len(CIDADES), n_unid, replace=False)
        unidades = [CIDADES[i][0] for i in idx]
        if cliente.startswith("CLIENTE BETA") and "CUIABÁ" not in unidades:
            unidades[0] = "CUIABÁ"                                  # usada no exemplo de relatório ESPECIAL
        peso_unid = rng.pareto(1.8, n_unid) + 0.3
        peso_unid /= peso_unid.sum()
        for _ in range(n_ops):
            cte += 1
            emissao = dias_uteis[rng.integers(len(dias_uteis))]
            classif = rng.choice(nomes_cl, p=prob_cl)
            fator = next((v for k, v in FATOR_FRETE.items() if classif.startswith(k)), 1.0)
            peso = float(np.round(rng.lognormal(7.3, 1.0) * fator, 2))
            frete = float(np.round(peso * rng.uniform(0.12, 0.45) + rng.uniform(80, 400), 2))
            valor_nf = float(np.round(frete * rng.uniform(12, 60), 2))
            forn, cid_rem, uf_rem = fornecedores[rng.choice(len(fornecedores), p=pesos_forn)]
            prazo = int(rng.choice([0, 1, 1, 2, 2, 2, 3, 3, 4, 5, 7]))
            entrega = np.busday_offset(emissao, prazo, roll="forward").astype(object)
            if rng.random() < 0.04:
                entrega = None                                       # entrega ainda não registrada
            linhas.append({
                "CTE": cte,
                "DATA EMISSÃO": emissao,
                "COLETA": None,
                "ENTREGA": entrega,
                "GRUPO_CLIENTE": cliente or None,
                "MUNICIPIO_PAG": unidades[rng.choice(n_unid, p=peso_unid)],
                "RAZAO_REMET": forn,
                "MUNICIPIO_REMET": cid_rem,
                "ESTADO_REMET": uf_rem,
                "CLASSIFICACAO": classif or None,
                "PESO": peso,
                "TOTAL_FRETE": frete,
                "VALOR_NF": valor_nf,
            })

    df = pd.DataFrame(linhas).sort_values(["DATA EMISSÃO", "CTE"]).reset_index(drop=True)
    for c in ["DATA EMISSÃO", "COLETA", "ENTREGA"]:
        df[c] = pd.to_datetime(df[c])
    df.to_excel(arquivo, index=False)
    return arquivo, len(df), ini, fim


if __name__ == "__main__":
    raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    arq, n, ini, fim = gerar_base(os.path.join(raiz, "dados_exemplo", "BASE_CONSOLIDADA_EXEMPLO.xlsx"))
    print(f"Base fictícia criada: {arq} | {n} linhas | {ini:%d/%m/%Y} a {fim:%d/%m/%Y}")
