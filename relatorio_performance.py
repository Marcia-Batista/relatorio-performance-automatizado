"""
Relatório de Performance automatizado: gera um PDF por cliente a partir de BASE_CONSOLIDADA*.xlsx e de um fundo_a4*.png.
É o mesmo código do notebook Relatorio_Performance.ipynb (células 1 a 5), em um arquivo só.
Para gerar dados de teste: python scripts/gerar_base_ficticia.py e python scripts/criar_fundo_generico.py
"""
# ============================================================
# 1) CONFIGURAÇÃO  (altere só aqui)
# ============================================================
# No Colab esta linha é:  !pip -q install fpdf2   (no computador: pip install -r requirements.txt)

# Clientes: deixe [] para gerar TODOS. Para gerar só alguns, escreva os nomes já limpos, ex.: ["CLIENTE ALFA", "CLIENTE BETA"].
# Nomes iguais são juntados num relatório só: tira "#" e "COMODITIES" (ex.: "CLIENTE ALFA - COMODITIES #" -> "CLIENTE ALFA").
CLIENTES       = []
IGNORAR        = ["SEM GRUPO DEFINIDO"]   # grupos que não viram relatório (linhas sem grupo)

# Relatórios especiais (gerados depois de todos): um relatório só de UMA unidade de um cliente.
# Formato: (cliente, unidade em MUNICIPIO_PAG). Deixe [] se não precisar.
ESPECIAIS      = [("CLIENTE BETA", "CUIABÁ")]
# Período (pela DATA EMISSÃO). Deixe None para calcular sozinho: os 3 últimos meses FECHADOS
# (ex.: rodando em dezembro -> 01/09 a 30/11). Para fixar, escreva as datas, ex.: "01/07/2026" e "30/09/2026".
DATA_INI       = None
DATA_FIM       = None
FORMATO        = "PAGINA_UNICA"     # "PAGINA_UNICA" = uma página comprida (modelo da supervisão) | "A4" = várias folhas A4
COLUNA_UNIDADE = "MUNICIPIO_PAG"    # coluna usada em "Dados operacionais por unidade"
ARQ_BASE       = "BASE_CONSOLIDADA*.xlsx"
ARQ_FUNDO      = "fundo_a4*"        # imagem de fundo (png ou jpg) com cabeçalho, títulos das seções e rodapé
COR_DESTAQUE   = "#1F5F8B"          # cor das tabelas, barras e do card Emergenciais (use a cor da sua empresa)

# Modalidade de cada CLASSIFICACAO (igual ao BI). A chave vale para tudo que COMEÇA com ela
# (ex.: "LOTAÇÃO" pega LOTAÇÃO TRUCK, LOTAÇÃO CARRETA...). Valores aceitos:
# "Fracionados", "Lotações", "Emergenciais", "Excedentes" ou "FORA" (a linha sai do relatório inteiro).
MODALIDADES = {
    "FRACIONADO":       "Fracionados",
    "LOTAÇÃO":          "Lotações",       # LOTAÇÃO, 3/4, BITREM, CARRETA, TOCO, TRUCK, UTILITARIO, VUC-HR
    "URGENTE":          "Emergenciais",   # URGENTE 3/4, CARRETA, TOCO, TRUCK, UTILITARIO, VUC-HR
    "CTE COMPLEMENTAR": "Emergenciais",
    "SPOT EXCL VUC HR": "Emergenciais",   # visto no filtro do card Emergenciais do BI
    "EXCEDENTE":        "Excedentes",     # EXCEDENTE PRANCHA
    "MOTORISTA FROTA PROPRIA": "Fracionados",
    "(VAZIO)":          "Fracionados",    # linhas sem CLASSIFICACAO
    "SPOT":             "FORA",           # demais SPOT (fracionado, prancha, excl 3/4, excl bitrem...) ficam fora
}

from datetime import date, timedelta
if not DATA_INI or not DATA_FIM:
    _fim = date.today().replace(day=1) - timedelta(days=1)          # último dia do mês passado
    _ini = (_fim.replace(day=1) - timedelta(days=1)).replace(day=1)  # volta 2 meses
    _ini = (_ini - timedelta(days=1)).replace(day=1)
    DATA_INI, DATA_FIM = _ini.strftime("%d/%m/%Y"), _fim.strftime("%d/%m/%Y")
print("✅ Configuração pronta | Período:", DATA_INI, "a", DATA_FIM)


# ============================================================
# 2) LEITURA DA BASE E CÁLCULOS (mesmas regras do relatório manual)
# ============================================================
import re, glob
from datetime import datetime, timedelta, date
import numpy as np
import pandas as pd

import os, unicodedata
def _norm(t):
    t = unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]", "", t)

PLANILHAS = (".xlsx", ".xlsm", ".xls")
def procurar(padrao, extensoes):
    """Procura em /content (pasta do Colab), em todo o Google Drive montado e na raiz "/", ignorando maiúsc./minúsc.,
    espaço/underline e '(1)' no nome. Devolve (achados, todos_com_a_extensao)."""
    alvo = _norm(padrao.split("*")[0].split(".")[0])
    achados, todos = [], []
    raizes = [os.getcwd(), "/content", "/content/drive"]
    vistos = set()
    for raiz in raizes:
        if not os.path.isdir(raiz): continue
        for pasta, subs, arqs in os.walk(raiz):
            real = os.path.realpath(pasta)
            if real in vistos: subs[:] = []; continue
            vistos.add(real)
            subs[:] = [x for x in subs if not x.startswith(".") and x not in ("sample_data", "Trash", ".Trash-0")]
            if pasta.count(os.sep) > 9: subs[:] = []
            for arq in arqs:
                if arq.lower().endswith(extensoes):
                    caminho = os.path.join(pasta, arq)
                    todos.append(caminho)
                    if alvo in _norm(arq): achados.append(caminho)
    for raiz in ["/", os.path.expanduser("~"), "/tmp"]:   # só o nível de cima (o painel às vezes abre em "/")
        if not os.path.isdir(raiz): continue
        for arq in os.listdir(raiz):
            caminho = os.path.join(raiz, arq)
            if os.path.isfile(caminho) and arq.lower().endswith(extensoes):
                todos.append(caminho)
                if alvo in _norm(arq): achados.append(caminho)
    achados = sorted(set(achados), key=os.path.getmtime, reverse=True)   # o mais novo primeiro
    return achados, sorted(set(todos))

arq_base, _planilhas = procurar(ARQ_BASE, PLANILHAS)
if not arq_base:
    raise FileNotFoundError(
        f"Não achei a base '{ARQ_BASE}' nem na pasta do Colab, nem no Google Drive, nem em \"/\".\n"
        "  - Se subiu agora, ESPERE a bolinha de envio no painel de arquivos terminar (a base é grande).\n"
        "  - O nome precisa ter BASE_CONSOLIDADA e ser .xlsx (planilha do Google Sheets não serve: baixe como .xlsx).\n"
        f"  Planilhas que encontrei: {_planilhas[:30] or 'nenhuma'}")
df_raw = pd.read_excel(arq_base[0])
df_raw.columns = [str(c).strip() for c in df_raw.columns]
print("Base:", arq_base[0], "| linhas:", len(df_raw))

def conv_num(v):
    """Converte número em qualquer formato (1234.5 / '1.234,50' / 'R$ 1.234,50')."""
    if v is None or (isinstance(v, float) and np.isnan(v)): return 0.0
    if isinstance(v, (int, float, np.integer, np.floating)): return float(v)
    s = str(v).replace("R$", "").replace(" ", "").strip()
    if s in ("", "-", "nan", "None"): return 0.0
    if "," in s: s = s.replace(".", "").replace(",", ".")
    try: return float(s)
    except ValueError: return 0.0

def conv_data(v):
    """Converte data em qualquer formato (datetime, número do Excel, '31/12/2026', '2026-12-31')."""
    if v is None or (isinstance(v, float) and np.isnan(v)) or v is pd.NaT: return None
    if isinstance(v, (datetime, pd.Timestamp)): return None if pd.isna(v) else v.date()
    if isinstance(v, date): return v
    if isinstance(v, (int, float, np.integer, np.floating)):
        return (datetime(1899, 12, 30) + timedelta(days=int(v))).date() if 20000 <= v <= 80000 else None
    s = str(v).strip().split(" ")[0]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%m/%d/%Y"):
        try: return datetime.strptime(s, fmt).date()
        except ValueError: pass
    return None

for c in ["TOTAL_FRETE", "PESO", "VALOR_NF"]:
    df_raw[c] = df_raw[c].map(conv_num)

df_raw["_EMISSAO"] = df_raw["DATA EMISSÃO"].map(conv_data)
df_raw["_COLETA"]  = df_raw["COLETA"].map(conv_data)
df_raw["_ENTREGA"] = df_raw["ENTREGA"].map(conv_data)

d_ini = datetime.strptime(DATA_INI, "%d/%m/%Y").date()
d_fim = datetime.strptime(DATA_FIM, "%d/%m/%Y").date()
df = df_raw[df_raw["_EMISSAO"].map(lambda d: isinstance(d, date) and d_ini <= d <= d_fim)].copy()

def limpar_cliente(nome):
    """Junta variações do mesmo cliente: tira "#" e "COMODITIES". Ex.: "CLIENTE ALFA - COMODITIES #" -> "CLIENTE ALFA"."""
    if pd.isna(nome) or not str(nome).strip(): return "SEM GRUPO DEFINIDO"
    t = str(nome).replace("#", "")
    t = re.sub(r"\s*[-–]?\s*COM+ODITIES\b", "", t, flags=re.IGNORECASE)
    t = re.sub(r"\s+", " ", t).strip(" -–").upper()
    return t or "SEM GRUPO DEFINIDO"

df["CLIENTE_UNIFICADO"] = df["GRUPO_CLIENTE"].map(limpar_cliente)
for c in ["RAZAO_REMET", "MUNICIPIO_REMET", "ESTADO_REMET", COLUNA_UNIDADE]:   # tira caracteres invisíveis
    df[c] = df[c].map(lambda v: re.sub(r"[\x00-\x1f\x7f-\x9f]", "", v) if isinstance(v, str) else v)

# Prazo (dias úteis) = mesma fórmula do BI: NETWORKDAYS(DATA EMISSÃO, ENTREGA) - 1.
# Sem entrega = fica em branco. Entrega antes da emissão conta 0 dias úteis -> -1,00 (igual ao manual).
def dias_uteis(r):
    ini, fim = r["_EMISSAO"], r["_ENTREGA"]
    if not isinstance(ini, date) or not isinstance(fim, date): return np.nan
    n = np.busday_count(ini, fim + timedelta(days=1)) if fim >= ini else 0
    return float(n - 1)
df["LEAD_TIME"] = df.apply(dias_uteis, axis=1)

MESES_PT = {1:"janeiro",2:"fevereiro",3:"março",4:"abril",5:"maio",6:"junho",7:"julho",8:"agosto",9:"setembro",10:"outubro",11:"novembro",12:"dezembro"}
df["ANO"] = df["_EMISSAO"].map(lambda d: d.year)
df["MES_NUM"] = df["_EMISSAO"].map(lambda d: d.month)
df["MES_NOME"] = df["MES_NUM"].map(MESES_PT)
df["UNIDADE"] = df[COLUNA_UNIDADE].fillna("NÃO INFORMADO").astype(str).str.strip().str.upper()

# Modalidades: usa o mapa MODALIDADES da célula 1 (a chave mais longa que combina com o começo do texto).
df["_CLASS"] = df["CLASSIFICACAO"].fillna("").astype(str).str.upper().str.strip().replace("", "(VAZIO)")
chaves = sorted(MODALIDADES, key=len, reverse=True)
def achar_modalidade(c):
    for k in chaves:
        if c.startswith(k.upper()): return MODALIDADES[k] or "SEM MODALIDADE"
    return "SEM MODALIDADE"
df["MODALIDADE"] = df["_CLASS"].map(achar_modalidade)
fora = df[df["MODALIDADE"] == "FORA"]
if len(fora):
    print(f"   Linhas marcadas como FORA no MODALIDADES (saem do relatório): {len(fora)} | R$ {fora['TOTAL_FRETE'].sum():,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + "")
df = df[df["MODALIDADE"] != "FORA"].copy()

from decimal import Decimal, ROUND_HALF_UP
def fmt_br(v, dec=2):
    v = 0 if pd.isna(v) else v
    v = float(Decimal(repr(round(float(v), 9))).quantize(Decimal(1).scaleb(-dec), rounding=ROUND_HALF_UP))  # arredonda como o BI
    return f"{v:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_card(v):
    if pd.isna(v) or abs(v) < 0.005: return "--"
    if v >= 1_000_000: return f"{fmt_br(v / 1_000_000)} Mi"
    if v >= 1_000:     return f"{fmt_br(v / 1_000)} Mil"
    return fmt_br(v)

def agrega(g):
    out = g.agg(Fat=("TOTAL_FRETE", "sum"), Peso=("PESO", "sum"), Ops=("TOTAL_FRETE", "size"),
                NF=("VALOR_NF", "sum"), Prazo=("LEAD_TIME", "mean")).reset_index()
    out["PesoKG"] = np.where(out["Peso"] > 0, out["Fat"] / out["Peso"].replace(0, np.nan), 0)
    out["PctNF"]  = np.where(out["NF"] > 0, out["Fat"] / out["NF"].replace(0, np.nan) * 100, 0)
    return out

def preparar(sub_cliente):
    """Calcula todas as tabelas de um cliente (as funções de gráfico e PDF usam estes nomes)."""
    global sub, df_global, df_unidade, total_fat, total_peso, total_ops, total_nf, peso_kg_tot, pct_nf_tot, prazo_tot
    global val_mod, sem_mod, df_forn, df_reg, df_cid
    sub = sub_cliente
    df_global  = agrega(sub.groupby(["ANO", "MES_NUM", "MES_NOME"])).sort_values(["ANO", "MES_NUM"])
    df_unidade = agrega(sub.groupby("UNIDADE")).sort_values("Fat", ascending=False).rename(columns={"UNIDADE": "Unidade"})
    total_fat, total_peso, total_ops, total_nf = sub["TOTAL_FRETE"].sum(), sub["PESO"].sum(), len(sub), sub["VALOR_NF"].sum()
    peso_kg_tot = total_fat / total_peso if total_peso > 0 else 0
    pct_nf_tot  = total_fat / total_nf * 100 if total_nf > 0 else 0
    prazo_tot   = sub["LEAD_TIME"].mean()
    val_mod = {k: sub.loc[sub["MODALIDADE"] == k, "TOTAL_FRETE"].sum() for k in ["Fracionados", "Lotações", "Emergenciais", "Excedentes"]}
    sem_mod = total_fat - sum(val_mod.values())
    df_forn = sub.groupby(sub["RAZAO_REMET"].fillna("NÃO INFORMADO"))["TOTAL_FRETE"].sum().sort_values(ascending=False).head(12).reset_index()
    df_reg = sub.assign(UF=sub["ESTADO_REMET"].fillna("").astype(str).str.strip().str.upper()) \
                .groupby("UF")["TOTAL_FRETE"].sum().sort_values(ascending=False).reset_index()
    df_reg = df_reg[df_reg["TOTAL_FRETE"] > 0].copy()
    df_reg["Pct"] = df_reg["TOTAL_FRETE"] / total_fat * 100 if total_fat else 0
    df_cid = sub.groupby(sub["MUNICIPIO_REMET"].fillna("").astype(str).str.strip().str.upper())["TOTAL_FRETE"].sum() \
                .sort_values(ascending=False).head(14).rename_axis("Cidade").reset_index()
    df_cid = df_cid[df_cid["TOTAL_FRETE"] > 0].copy()
    df_cid["Pct"] = df_cid["TOTAL_FRETE"] / total_fat * 100 if total_fat else 0

# Lista de relatórios a gerar
grupos = sorted(g for g in df["CLIENTE_UNIFICADO"].unique() if g not in IGNORAR)
if CLIENTES:
    pedidos = [limpar_cliente(c) for c in CLIENTES]
    faltando = [c for c in pedidos if c not in grupos]
    if faltando: print("⚠️ Clientes sem movimento no período:", faltando)
    grupos = [g for g in grupos if g in pedidos]

print(f"✅ Base pronta | Período: {DATA_INI} a {DATA_FIM} | Linhas no período: {len(df)} | Relatórios a gerar: {len(grupos)} + {len(ESPECIAIS)} especial(is)")
juntados = df.groupby("CLIENTE_UNIFICADO")["GRUPO_CLIENTE"].unique()
juntados = {k: list(v) for k, v in juntados.items() if len(v) > 1}
if juntados:
    print("   Nomes juntados num relatório só:")
    for k, v in juntados.items(): print(f"     {k}  <-  {v}")
sem = df[(df["MODALIDADE"] == "SEM MODALIDADE") & df["CLIENTE_UNIFICADO"].isin(grupos)]
if len(sem):
    print("   ⚠️ ATENÇÃO: classificações sem modalidade definida (ficam FORA dos cards). Defina no MODALIDADES (célula 1):")
    for (cli, cl), v in sem.groupby(["CLIENTE_UNIFICADO", "_CLASS"])["TOTAL_FRETE"].sum().items():
        print(f"     {cli}: {cl} = R$ {fmt_br(v)}")


# ============================================================
# 3) FONTES, FUNDO E FUNÇÕES DOS GRÁFICOS / MAPA
# ============================================================
import os, json, math, urllib.request
from io import BytesIO
from concurrent.futures import ThreadPoolExecutor
from PIL import Image
import matplotlib
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.collections import PolyCollection

# ---------- Fonte parecida com a do Power BI (Lato); se não baixar, usa DejaVu ----------
FONTE_REG, FONTE_BOLD = "Lato-Regular.ttf", "Lato-Bold.ttf"
for arq in (FONTE_REG, FONTE_BOLD):
    if not os.path.exists(arq):
        try: urllib.request.urlretrieve(f"https://raw.githubusercontent.com/google/fonts/main/ofl/lato/{arq}", arq)
        except Exception as e: print("Não baixou a fonte Lato:", e)
if not (os.path.exists(FONTE_REG) and os.path.exists(FONTE_BOLD)):
    pasta = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
    FONTE_REG, FONTE_BOLD = os.path.join(pasta, "DejaVuSans.ttf"), os.path.join(pasta, "DejaVuSans-Bold.ttf")
for arq in (FONTE_REG, FONTE_BOLD): font_manager.fontManager.addfont(arq)
NOME_FONTE = font_manager.FontProperties(fname=FONTE_REG).get_name()
plt.rcParams.update({"font.family": NOME_FONTE, "axes.unicode_minus": False})

# ---------- Cores ----------
COR_TXT, COR_TXT2 = "#252423", "#605E5C"
COR_VERM, COR_CINZA_BAR, COR_ESCURO = COR_DESTAQUE, "#C3C8CE", "#3B444D"
RGB_DESTAQUE = tuple(int(COR_DESTAQUE.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
MM = 1 / 25.4   # mm -> polegadas
DPI = 300

def nova_fig(w_mm, h_mm):
    """Figura no tamanho EXATO em que vai entrar no PDF (nada fica esticado)."""
    return plt.figure(figsize=(w_mm * MM, h_mm * MM), dpi=DPI)

def passo_bonito(vmax, n=2.5):
    for p in [0.01, 0.02, 0.025, 0.05, 0.1, 0.2, 0.25, 0.5, 1, 2, 2.5, 5, 10, 20, 25, 50, 100, 200, 500]:
        if vmax / p <= n: return p
    return 10 ** math.ceil(math.log10(vmax))

# ---------- Fundo: separa cabeçalho, títulos das seções e rodapé (sem distorcer) ----------
arq_fundo, _imgs = procurar(ARQ_FUNDO, (".png", ".jpg", ".jpeg"))
if not arq_fundo: raise FileNotFoundError(f"Não achei a imagem de fundo '{ARQ_FUNDO}' (png/jpg) nem na pasta do Colab nem no Google Drive. Imagens encontradas: {_imgs[:30] or 'nenhuma'}")
fundo = Image.open(arq_fundo[0]).convert("RGB")
FW, FH = fundo.size
ESC = 210 / FW                                    # mm por pixel do fundo
cinza = np.asarray(fundo.convert("L"))
linhas = (cinza < 235).any(axis=1)
faixas, ini = [], None
for y, tem in enumerate(linhas):
    if tem and ini is None: ini = y
    if not tem and ini is not None: faixas.append((ini, y)); ini = None
if ini is not None: faixas.append((ini, FH))
_juntas = [faixas[0]]                             # junta faixas muito próximas (ex.: o til de "REGIÕES" separado das letras)
for f in faixas[1:]:
    if f[0] - _juntas[-1][1] < FH * 0.006: _juntas[-1] = (_juntas[-1][0], f[1])
    else: _juntas.append(f)
faixas = _juntas
cab_px, rod_px, tit_px = faixas[0], faixas[-1], faixas[1:-1]

CORTE_TOPO = int(cab_px[1] * 0.15)                # tira um pouco do céu
fundo.crop((0, CORTE_TOPO, FW, cab_px[1])).save("_cabecalho.jpg", quality=90)
CAB_H = (cab_px[1] - CORTE_TOPO) * ESC
fundo.crop((0, rod_px[0], FW, rod_px[1])).save("_rodape.png")
ROD_H = (rod_px[1] - rod_px[0]) * ESC
ROD_Y = 297 - (FH - rod_px[1]) * ESC - ROD_H
if ROD_Y > 297 - ROD_H - 3: ROD_Y = 297 - ROD_H - 5

# posição do título "RELATÓRIO DE PERFORMANCE" para escrever cliente | período logo abaixo
arr = np.asarray(fundo).astype(int)
zona = arr[int(cab_px[1] * 0.45):cab_px[1], int(FW * 0.03):int(FW * 0.6)]
branco = (zona > 235).all(axis=2)
ys, xs = np.where(branco)
if len(ys):
    TIT_BASE = (ys.max() + int(cab_px[1] * 0.45) - CORTE_TOPO) * ESC
    TIT_X = (xs.min() + int(FW * 0.03)) * ESC
else:
    TIT_BASE, TIT_X = CAB_H * 0.62, 18

# fim da faixa colorida do cabeçalho (o texto cliente | período tem que caber até aqui)
_cab = arr[CORTE_TOPO:cab_px[1]]
_verm = np.abs(_cab - np.array(RGB_DESTAQUE)).sum(axis=2) < 60      # pixels da cor de destaque
_col = np.where(_verm.mean(axis=0) > 0.3)[0]
FAIXA_FIM = _col.max() * ESC if len(_col) and _col.max() * ESC > TIT_X + 40 else 200

TITULOS = {}
nomes_tit = ["GLOBAIS", "UNIDADE", "REGIOES"]
for nome, (y0, y1) in zip(nomes_tit, tit_px):
    cols = np.where((cinza[y0:y1] < 235).any(axis=0))[0]
    x0, x1 = max(cols.min() - 4, 0), min(cols.max() + 4, FW)
    img = f"_tit_{nome}.png"
    fundo.crop((x0, y0 - 3, x1, y1 + 3)).save(img)
    TITULOS[nome] = (img, x0 * ESC, (x1 - x0) * ESC, (y1 - y0 + 6) * ESC)
print("✅ Fundo separado: cabeçalho %.0f mm | rodapé %.0f mm | títulos: %d" % (CAB_H, ROD_H, len(TITULOS)))

# ---------- Gráfico: Histórico de Faturamento Mensal ----------
def graf_mensal(arq, w, h):
    fig = nova_fig(w, h)
    fig.text(0.5, 0.97, "Histórico de Faturamento Mensal", ha="center", va="top", fontsize=7.5, fontweight="bold", color=COR_TXT)
    ax = fig.add_axes([0.055, 0.2, 0.935, 0.6])
    div, un = (1e6, "Mi") if df_global["Fat"].max() >= 100_000 else (1e3, "Mil")
    v = (df_global["Fat"] / div).tolist(); x = range(len(v))
    ax.bar(x, v, width=0.82, color=COR_CINZA_BAR, zorder=2)
    vmax = max(v) if v and max(v) > 0 else 1; p = passo_bonito(vmax)
    ax.set_ylim(0, vmax * 1.18)
    ticks = np.arange(0, vmax * 1.18, p); dec = 2 if p < 0.1 else (1 if p < 1 else 0)
    ax.set_yticks(ticks); ax.set_yticklabels([f"{fmt_br(t, dec)} {un}" for t in ticks])
    for xi, vi in zip(x, v):
        ax.text(xi, vi + vmax * 0.035, f"{fmt_br(vi)} {un}", ha="center", va="bottom", fontsize=5.6, color=COR_TXT2)
    ax.set_xticks(list(x)); ax.set_xticklabels(df_global["MES_NOME"].tolist())
    anos = sorted(set(df_global["ANO"]))
    ax.set_xlabel(" / ".join(str(a) for a in anos), fontsize=5.4, color=COR_TXT2, labelpad=1.5)
    ax.tick_params(axis="both", labelsize=5.4, colors=COR_TXT2, length=0, pad=2)
    ax.yaxis.grid(True, linestyle=(0, (1, 2)), color="#C8C8C8", linewidth=0.5, zorder=0)
    for s in ax.spines.values(): s.set_visible(False)
    fig.savefig(arq, dpi=DPI, transparent=True); plt.close(fig)

# ---------- Gráfico: Relação de Custo & Peso por Unidade ----------
def graf_unidade(arq, w, h):
    n = int(max(8, min(len(df_unidade), w / 5.2)))
    d = df_unidade.head(n)
    fig = nova_fig(w, h)
    fig.text(0.5, 0.985, "Relação de Custo & Peso por Unidade", ha="center", va="top", fontsize=7.5, fontweight="bold", color=COR_TXT)
    rodape_mm = 20.0
    ax = fig.add_axes([0.02, rodape_mm / h, 0.97, 1 - rodape_mm / h - 7.5 / h])
    x = np.arange(len(d)); bw = 0.38
    fr, ps = d["Fat"].values / 1e6, d["Peso"].values / 1e6
    ax.bar(x - bw / 2, fr, width=bw, color=COR_VERM, zorder=2)
    ax.bar(x + bw / 2, ps, width=bw, color="#B3B3B3", zorder=2)
    vmax = max(fr.max(), ps.max(), 1e-9) if len(d) else 1
    ax.set_ylim(0, vmax * 1.16)
    folga = (max(len(d), 8) - len(d)) / 2                      # poucas unidades: barras centralizadas
    ax.set_xlim(-0.6 - folga, len(d) - 0.4 + folga)
    for xi, vi in zip(x, fr):
        ax.text(xi - bw / 2, vi + vmax * 0.02, f"{fmt_br(vi)} Mi", ha="center", va="bottom", fontsize=3.9, color=COR_TXT2)
    nomes = [u if len(u) <= 11 else u[:10] + "..." for u in d["Unidade"]]
    ax.set_xticks(x); ax.set_xticklabels(nomes, rotation=90, fontsize=4.6, color=COR_TXT2)
    ax.set_yticks([]); ax.tick_params(length=0, pad=1.5)
    for s in ax.spines.values(): s.set_visible(False)
    leg = [plt.Line2D([], [], marker="o", ls="", color=COR_VERM, markersize=3.5, label="Total Frete"),
           plt.Line2D([], [], marker="o", ls="", color="#B3B3B3", markersize=3.5, label="Total Peso")]
    fig.legend(handles=leg, loc="lower center", ncol=2, frameon=False, fontsize=5.4, handletextpad=0.1,
               columnspacing=0.8, bbox_to_anchor=(0.5, 0.0), labelcolor=COR_TXT2)
    fig.savefig(arq, dpi=DPI, transparent=True); plt.close(fig)

# ---------- Gráficos: Custos Logísticos por Região / Cidade ----------
def graf_barras_h(arq, d, col, titulo, w, h, largura_rotulo_mm):
    fig = nova_fig(w, h)
    fig.text(0.5, 0.995, titulo, ha="center", va="top", fontsize=7.2, fontweight="bold", color=COR_TXT)
    esq = largura_rotulo_mm / w
    ax = fig.add_axes([esq, 4.5 / h, 0.98 - esq, 1 - 4.5 / h - 7 / h])
    d = d.iloc[::-1]
    y = np.arange(len(d)); v = d["Pct"].values
    ax.barh(y, v, height=0.72, color=COR_ESCURO, zorder=2)
    vmax = v.max() if len(v) and v.max() > 0 else 1
    ax.set_xlim(0, vmax * 1.32); ax.set_ylim(len(d) - 0.4 - max(len(d), 8), len(d) - 0.4)   # poucas linhas: barras finas, no topo
    p = 50 if vmax > 40 else (10 if vmax > 8 else passo_bonito(vmax))
    ticks = np.arange(0, vmax * 1.32, p)
    ax.set_xticks(ticks); ax.set_xticklabels([f"{t:.0f}%" for t in ticks])
    ax.set_yticks(y); ax.set_yticklabels(d[col].tolist())
    for yi, vi in zip(y, v):
        ax.text(vi + vmax * 0.03, yi, f"{fmt_br(vi)}%", va="center", fontsize=5.0, color=COR_TXT2)
    ax.tick_params(axis="y", labelsize=5.0, colors=COR_TXT2, length=0, pad=2)
    ax.tick_params(axis="x", labelsize=5.0, colors=COR_TXT2, length=0, pad=1.5)
    ax.xaxis.grid(True, linestyle=(0, (1, 2)), color="#D0D0D0", linewidth=0.5, zorder=0)
    for s in ax.spines.values(): s.set_visible(False)
    fig.savefig(arq, dpi=DPI, transparent=True); plt.close(fig)

# ---------- Mapa (estilo Bing do Power BI, desenhado aqui mesmo: não precisa de chave de API) ----------
CAPITAIS = {  # UF: (lon, lat, cidade)
    "AC": (-67.81, -9.97, "Rio Branco"), "AL": (-35.73, -9.67, "Maceió"), "AP": (-51.07, 0.03, "Macapá"),
    "AM": (-60.02, -3.12, "Manaus"), "BA": (-38.50, -12.97, "Salvador"), "CE": (-38.54, -3.72, "Fortaleza"),
    "DF": (-47.88, -15.79, "Brasília"), "ES": (-40.31, -20.32, "Vitória"), "GO": (-49.25, -16.68, "Goiânia"),
    "MA": (-44.30, -2.53, "São Luís"), "MT": (-56.10, -15.60, "Cuiabá"), "MS": (-54.62, -20.47, "Campo Grande"),
    "MG": (-43.94, -19.92, "Belo Horizonte"), "PA": (-48.50, -1.46, "Belém"), "PB": (-34.86, -7.12, "João Pessoa"),
    "PR": (-49.27, -25.43, "Curitiba"), "PE": (-34.88, -8.05, "Recife"), "PI": (-42.80, -5.09, "Teresina"),
    "RJ": (-43.17, -22.91, "Rio de Janeiro"), "RN": (-35.21, -5.79, "Natal"), "RS": (-51.23, -30.03, "Porto Alegre"),
    "RO": (-63.90, -8.76, "Porto Velho"), "RR": (-60.67, 2.82, "Boa Vista"), "SC": (-48.55, -27.60, "Florianópolis"),
    "SP": (-46.63, -23.55, "São Paulo"), "SE": (-37.07, -10.91, "Aracaju"), "TO": (-48.33, -10.18, "Palmas"),
}
R_TERRA = 6378137.0
ORIG = math.pi * R_TERRA; MUNDO = 2 * ORIG

def merc(lon, lat):
    lon, lat = np.asarray(lon, float), np.asarray(lat, float)
    return R_TERRA * np.radians(lon), R_TERRA * np.log(np.tan(np.pi / 4 + np.radians(lat) / 2))

def baixar_camada(arq, url):
    if not os.path.exists(arq):
        urllib.request.urlretrieve(url, arq)
    with open(arq, encoding="utf-8") as f: return json.load(f)

from functools import lru_cache
@lru_cache(maxsize=1)
def carregar_camadas_mapa():
    """Camadas vetoriais públicas (sem chave de API): Natural Earth + estados do IBGE."""
    NE = "https://raw.githubusercontent.com/nvkelso/natural-earth-vector/master/geojson/"
    paises = baixar_camada("_ne_paises.geojson", NE + "ne_50m_admin_0_countries.geojson")
    estados = baixar_camada("brazil-states.geojson", "https://raw.githubusercontent.com/codeforamerica/click_that_hood/master/public/data/brazil-states.geojson")
    if not os.path.exists("_rodovias_am_sul.json"):        # baixa 1 vez e guarda só a América do Sul
        rod = baixar_camada("_ne_rodovias.geojson", NE + "ne_10m_roads.geojson")
        linhas = []
        for ft in rod["features"]:
            p = ft["properties"]
            if p.get("continent") != "South America" or p.get("type") in ("Ferry Route", "Ferry, seasonal", "Track"): continue
            g = ft["geometry"]; partes = g["coordinates"] if g["type"] == "MultiLineString" else [g["coordinates"]]
            for l in partes: linhas.append([p["type"], l])
        json.dump(linhas, open("_rodovias_am_sul.json", "w"))
        os.remove("_ne_rodovias.geojson")
    rodovias = json.load(open("_rodovias_am_sul.json"))
    cidades = baixar_camada("_ne_cidades.geojson", NE + "ne_10m_populated_places_simple.geojson")
    return paises, estados, rodovias, cidades

def aneis(geom):
    partes = geom["coordinates"] if geom["type"] == "MultiPolygon" else [geom["coordinates"]]
    return [np.array(pol[0]) for pol in partes]

def centro_poligono(ring):
    x, y = ring[:, 0], ring[:, 1]
    a = x[:-1] * y[1:] - x[1:] * y[:-1]; A = a.sum() / 2
    if abs(A) < 1e-9: return x.mean(), y.mean()
    return ((x[:-1] + x[1:]) * a).sum() / (6 * A), ((y[:-1] + y[1:]) * a).sum() / (6 * A)

from matplotlib import patheffects
HALO = [patheffects.withStroke(linewidth=1.4, foreground="white")]
NOMES_PAISES = {"PRY": "PARAGUAI", "BOL": "BOLÍVIA", "ARG": "ARGENTINA", "URY": "URUGUAI", "PER": "PERU",
                "COL": "COLÔMBIA", "VEN": "VENEZUELA", "GUY": "GUIANA", "SUR": "SURINAME", "CHL": "CHILE"}

def desenhar_mapa_base(ax, x0, x1, y0, y1):
    """Mapa no estilo Bing do Power BI: mar azul, terra creme, divisas tracejadas, rodovias e nomes."""
    paises, estados, rodovias, cidades = carregar_camadas_mapa()
    ax.add_patch(plt.Rectangle((x0, y0), x1 - x0, y1 - y0, facecolor="#A9C8F5", edgecolor="none", zorder=0))
    terra = []
    for ft in paises["features"]:
        for r in aneis(ft["geometry"]):
            mx, my = merc(r[:, 0], r[:, 1]); terra.append(np.column_stack([mx, my]))
    ax.add_collection(PolyCollection(terra, facecolor="#F1EEE8", edgecolor="#9C9AA3", linewidth=0.7, zorder=1))
    est = []
    for ft in estados["features"]:
        for r in aneis(ft["geometry"]):
            mx, my = merc(r[:, 0], r[:, 1]); est.append(np.column_stack([mx, my]))
    ax.add_collection(PolyCollection(est, facecolor="none", edgecolor="#B79CCB", linewidth=0.55, linestyle=(0, (3, 1.5)), zorder=2))
    seg_p, seg_s = [], []
    for tipo, l in rodovias:
        l = np.array(l); mx, my = merc(l[:, 0], l[:, 1])
        (seg_p if tipo in ("Major Highway", "Beltway") else seg_s).append(np.column_stack([mx, my]))
    from matplotlib.collections import LineCollection
    ax.add_collection(LineCollection(seg_s, colors="#E5C7DA", linewidths=0.45, zorder=3))
    ax.add_collection(LineCollection(seg_p, colors="#D6A6C6", linewidths=0.75, zorder=3))
    ax.add_collection(PolyCollection([np.array([[x0, y0], [x1, y0], [x1, y1], [x0, y1]])], facecolor="none", edgecolor="none"))
    def dentro(px, py, m=0.04):
        return x0 + (x1 - x0) * m < px < x1 - (x1 - x0) * m and y0 + (y1 - y0) * m < py < y1 - (y1 - y0) * m
    # nomes dos estados (maiúsculo, cinza-roxo como no Bing)
    for ft in estados["features"]:
        maior = max(aneis(ft["geometry"]), key=len)
        cx, cy = merc(*centro_poligono(maior))
        if dentro(cx, cy):
            ax.text(cx, cy, str(ft["properties"]["name"]).upper(), fontsize=4.6, color="#6F6A78", ha="center", va="center",
                    zorder=6, path_effects=HALO, clip_on=True)
    # países vizinhos
    for ft in paises["features"]:
        a3 = ft["properties"].get("ADM0_A3")
        if a3 in NOMES_PAISES:
            maior = max(aneis(ft["geometry"]), key=len); cx, cy = merc(*centro_poligono(maior))
            if dentro(cx, cy, 0.0): ax.text(cx, cy, NOMES_PAISES[a3], fontsize=6.5, fontweight="bold", color="#555060", ha="center", va="center", zorder=6, path_effects=HALO, clip_on=True)
    # cidades: capitais + cidades grandes
    for ft in cidades["features"]:
        p = ft["properties"]
        if p.get("adm0name") != "Brazil": continue
        if not (p.get("adm1cap") or p.get("featurecla", "").startswith("Admin-1 capital") or p.get("adm0cap") or (p.get("pop_max") or 0) >= 1_000_000): continue
        cx, cy = merc(p["longitude"], p["latitude"])
        if not dentro(cx, cy): continue
        ax.scatter(cx, cy, s=3, color="#4A4A4A", zorder=7)
        ax.text(cx, cy - (y1 - y0) * 0.008, p["name"], fontsize=5.6, color="#2E2E2E", ha="center", va="top", zorder=7, path_effects=HALO, clip_on=True)
    # "BRASIL"
    bx, by = merc(-53.5, -9.5)
    if dentro(bx, by): ax.text(bx, by, "BRASIL", fontsize=8, fontweight="bold", color="#3F3A47", ha="center", va="center", zorder=6, path_effects=HALO)

def graf_mapa(arq, w, h):
    pts = [(CAPITAIS[u][0], CAPITAIS[u][1], v) for u, v in zip(df_reg["UF"], df_reg["TOTAL_FRETE"]) if u in CAPITAIS]
    if not pts: pts = [(-47.9, -15.8, 1.0)]
    lons, lats, vals = map(np.array, zip(*pts))
    lon0, lon1 = min(lons.min() - 3, -52), max(lons.max() + 3, -38)
    lat0, lat1 = min(lats.min() - 2.5, -26), max(lats.max() + 3, -10)
    x0, y0 = merc(lon0, lat0); x1, y1 = merc(lon1, lat1)
    asp = w / h; cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    if (x1 - x0) / (y1 - y0) > asp: hh = (x1 - x0) / asp; y0, y1 = cy - hh / 2, cy + hh / 2
    else: ww = (y1 - y0) * asp; x0, x1 = cx - ww / 2, cx + ww / 2
    fig = nova_fig(w, h); ax = fig.add_axes([0, 0, 1, 1])
    try:
        desenhar_mapa_base(ax, x0, x1, y0, y1)
    except Exception as e:
        print("   (não consegui baixar as camadas do mapa:", e, ")")
    bx, by = merc(lons, lats)
    rmax = w * 0.11 * 72 / 25.4; rmin = 2.2 * 72 / 25.4 / 2
    raios = rmin + (rmax - rmin) * np.sqrt(vals / vals.max())
    ax.scatter(bx, by, s=(2 * raios) ** 2, facecolor=(0.42, 0.61, 0.95, 0.55), edgecolor=(0.27, 0.47, 0.88, 0.95), linewidth=0.8, zorder=8)
    ax.set_xlim(x0, x1); ax.set_ylim(y0, y1); ax.set_axis_off()
    ax.text(0.985, 0.008, "Dados: Natural Earth / IBGE", transform=ax.transAxes, ha="right", va="bottom", fontsize=3.6, color="#555555", zorder=9)
    fig.savefig(arq, dpi=DPI, pil_kwargs={"quality": 88}); plt.close(fig)

print("✅ Funções de gráficos e mapa prontas")


# ============================================================
# 4) FUNÇÃO QUE MONTA O PDF DE UM CLIENTE
# ============================================================
from fpdf import FPDF
from fpdf.enums import XPos, YPos

X0, LARG = 8.0, 194.0
TOPO = CAB_H + 4.0               # onde o conteúdo começa em cada página
LIMITE = ROD_Y - 3.0              # onde o conteúdo tem que terminar
ROTULO = ""   # muda a cada cliente

VERM = RGB_DESTAQUE; AZUL = (95, 155, 215); LINHA = (228, 228, 228); TXT = (37, 36, 35)

class RelatorioPDF(FPDF):
    def header(self):
        self.image("_cabecalho.jpg", x=0, y=0, w=210, h=CAB_H)
        tam, livre = 11.5, FAIXA_FIM - TIT_X - 4          # diminui a letra até caber na faixa colorida
        self.set_font("Rel", "B", tam)
        while self.get_string_width(ROTULO) + 2 > livre and tam > 6:
            tam -= 0.25; self.set_font("Rel", "B", tam)
        self.set_text_color(255, 255, 255)
        self.set_xy(TIT_X, TIT_BASE + 1.2); self.cell(livre, 6, ROTULO)
    def footer(self):
        self.image("_rodape.png", x=0, y=ROD_Y, w=210, h=ROD_H)

def gerar_pdf(nome_cliente, sub_cliente, arq_pdf):
    global ROTULO
    ROTULO = f"{nome_cliente} I {DATA_INI} A {DATA_FIM}"
    preparar(sub_cliente)
    pdf = RelatorioPDF(orientation="P", unit="mm", format="A4")
    pdf.add_font("Rel", "", FONTE_REG); pdf.add_font("Rel", "B", FONTE_BOLD)
    pdf.set_auto_page_break(False); pdf.set_margins(0, 0, 0); pdf.c_margin = 1.0

    def titulo_secao(nome, y):
        img, x, w, h = TITULOS[nome]
        pdf.image(img, x=x, y=y, w=w, h=h)
        return y + h + 4.0

    def cabecalho_tabela(cols, y, alt=5.4):
        pdf.set_xy(X0, y); pdf.set_fill_color(*VERM); pdf.set_text_color(255, 255, 255); pdf.set_font("Rel", "B", 6.0)
        for nome, lg, _ in cols: pdf.cell(lg, alt, " " + nome, align="L", fill=True)
        y += alt
        pdf.set_draw_color(*AZUL); pdf.set_line_width(0.35); pdf.line(X0, y, X0 + LARG, y)
        return y + 0.3

    def linha_tabela(cols, vals, y, alt, negrito=False, total=False):
        pdf.set_xy(X0, y); pdf.set_text_color(*TXT); pdf.set_font("Rel", "B" if negrito else "", 6.0)
        for (_, lg, al), v in zip(cols, vals):
            v = str(v)
            while pdf.get_string_width(v) > lg - 2 and len(v) > 4: v = v[:-4] + "..."
            pdf.cell(lg, alt, v, align=al)
        if total:
            pdf.set_draw_color(*AZUL); pdf.set_line_width(0.35); pdf.line(X0, y, X0 + LARG, y)
        else:
            pdf.set_draw_color(*LINHA); pdf.set_line_width(0.15); pdf.line(X0, y + alt, X0 + LARG, y + alt)
        return y + alt

    prazo_txt = lambda p: "" if pd.isna(p) else fmt_br(p)

    # ---------------- Página 1: Dados globais ----------------
    pdf.add_page()
    y = titulo_secao("GLOBAIS", TOPO)
    cols1 = [("Ano", 11, "L"), ("Mês", 21, "L"), ("Faturamento", 24, "R"), ("PESO", 24, "R"), ("Qtde. Operações", 21, "R"),
             ("Valor de NF", 30, "L"), ("Peso KG", 16, "R"), ("% sobre NF", 17, "R"), ("Média de Entrega (Dias úteis)", 30, "R")]
    y = cabecalho_tabela(cols1, y)
    for _, r in df_global.iterrows():
        y = linha_tabela(cols1, [r["ANO"], r["MES_NOME"], fmt_br(r["Fat"]), fmt_br(r["Peso"]), int(r["Ops"]), f"R$ {fmt_br(r['NF'])}",
                                 fmt_br(r["PesoKG"]), f"{fmt_br(r['PctNF'])}%", prazo_txt(r["Prazo"])], y, 4.3)
    y = linha_tabela(cols1, ["Total", "", fmt_br(total_fat), fmt_br(total_peso), total_ops, f"R$ {fmt_br(total_nf)}",
                             fmt_br(peso_kg_tot), f"{fmt_br(pct_nf_tot)}%", prazo_txt(prazo_tot)], y, 4.6, negrito=True, total=True)
    # ---------------- Dados por unidade ----------------
    cols2 = [("Unidade", 40, "L"), ("Faturamento", 23, "R"), ("Peso", 23, "R"), ("Qtde. Operações", 20, "R"), ("Valor de NF", 27, "L"),
             ("Peso KG", 16, "R"), ("% NF", 16, "R"), ("Média de Entrega (Dias úteis)", 29, "R")]
    H_CUSTO_MIN, H_CUSTO_MAX, H_CUSTO_MAX_SOZINHO = 46.0, 64.0, 80.0
    H_REG_MIN, H_REG_MAX = 108.0, 172.0
    H_TIT_REG = TITULOS["REGIOES"][3] + 4.0 + 3.0

    def onde_termina(alt_linha, y_ini):
        """Simula a tabela de unidades e devolve o espaço que sobra embaixo dela."""
        yy = y_ini + TITULOS["UNIDADE"][3] + 4.0 + 5.7
        for _ in range(len(df_unidade)):
            if yy + alt_linha > LIMITE: yy = TOPO + TITULOS["UNIDADE"][3] + 4.0 + 5.7
            yy += alt_linha
        if yy + 4.6 > LIMITE: yy = TOPO
        return LIMITE - (yy + 4.6) - 4.0

    PAGINA_CHEIA = LIMITE - TOPO
    def plano_blocos(sobra):
        """Decide onde vão 'Custo & Peso/Modalidade' e 'Regiões' sem deixar buraco.
        Devolve: modo, altura do bloco de custo, altura do bloco de regiões, buraco no meio, sobra no fim."""
        if sobra >= H_CUSTO_MIN + H_TIT_REG + H_REG_MIN:
            h_reg = min(H_REG_MAX, sobra - H_CUSTO_MIN - H_TIT_REG)
            h_cus = min(H_CUSTO_MAX, sobra - H_TIT_REG - h_reg)
            return "mesma_pagina", h_cus, h_reg, 0.0, sobra - H_TIT_REG - h_reg - h_cus
        if sobra >= H_CUSTO_MIN:
            h_cus = min(H_CUSTO_MAX_SOZINHO, sobra)
            h_reg = min(H_REG_MAX, PAGINA_CHEIA - H_TIT_REG + 3.0)
            return "regioes_na_proxima", h_cus, h_reg, sobra - h_cus, PAGINA_CHEIA - (H_TIT_REG - 3.0) - h_reg
        m, hc, hr, _, fim = plano_blocos(PAGINA_CHEIA)
        return "tudo_na_proxima", hc, hr, sobra, fim

    # O layout se adapta à quantidade de unidades: testa várias alturas de linha da tabela e do
    # gráfico mensal e escolhe a combinação que deixa menos espaço vazio no relatório.
    melhor = None
    for h_m in np.arange(38.0, 62.1, 2.0):
        for alt in np.arange(3.4, 4.61, 0.05):
            _, _, _, buraco, fim = plano_blocos(onde_termina(alt, y + 5 + h_m + 5))
            custo = buraco + 0.6 * fim + abs(alt - 3.8) * 6 + (h_m - 38) * 0.5
            if melhor is None or custo < melhor[0]: melhor = (custo, float(alt), float(h_m))
    _, ALT_U, H_MENSAL = melhor

    graf_mensal("g_mensal.png", LARG, H_MENSAL)
    y += 5; pdf.image("g_mensal.png", x=X0, y=y, w=LARG, h=H_MENSAL); y += H_MENSAL + 5

    y = titulo_secao("UNIDADE", y)
    y = cabecalho_tabela(cols2, y)
    for _, r in df_unidade.iterrows():
        if y + ALT_U > LIMITE:
            pdf.add_page(); y = titulo_secao("UNIDADE", TOPO); y = cabecalho_tabela(cols2, y)
        y = linha_tabela(cols2, [r["Unidade"], fmt_br(r["Fat"]), fmt_br(r["Peso"]), int(r["Ops"]), f"R$ {fmt_br(r['NF'])}",
                                 fmt_br(r["PesoKG"]), f"{fmt_br(r['PctNF'])}%", prazo_txt(r["Prazo"])], y, ALT_U)
    if y + 4.6 > LIMITE: pdf.add_page(); y = TOPO
    y = linha_tabela(cols2, ["Total", fmt_br(total_fat), fmt_br(total_peso), total_ops, f"R$ {fmt_br(total_nf)}",
                             fmt_br(peso_kg_tot), f"{fmt_br(pct_nf_tot)}%", prazo_txt(prazo_tot)], y, 4.6, negrito=True, total=True)
    y += 4.0

    modo, h_cus, h_reg, _, _ = plano_blocos(LIMITE - y)
    if modo == "tudo_na_proxima":
        pdf.add_page(); y = TOPO
        modo, h_cus, h_reg, _, _ = plano_blocos(LIMITE - y)

    # ---------------- Custo & Peso por unidade + Custos por modalidade ----------------
    def bloco_custo(y, h):
        w_graf = 118.0
        graf_unidade("g_unidade.png", w_graf, h)
        pdf.image("g_unidade.png", x=X0, y=y, w=w_graf, h=h)
        xc = X0 + w_graf + 3; wc = X0 + LARG - xc
        pdf.set_xy(xc, y + 0.3); pdf.set_font("Rel", "B", 7.6); pdf.set_text_color(*TXT)
        pdf.cell(wc, 4, "Custos por Modalidade", align="C")
        ycard = y + 7.0; gap = 1.2
        cw = (wc - gap) / 2; ch = min((h - 7.0 - 9.0 - gap) / 2, 30)
        estilos = {  # fundo, cor do valor, cor do rótulo
            "Fracionados":  ((230, 230, 230), (37, 36, 35), (96, 94, 92)),
            "Lotações":     ((62, 73, 84), (255, 255, 255), (235, 235, 235)),
            "Emergenciais": (RGB_DESTAQUE, (255, 255, 255), (235, 240, 245)),
            "Excedentes":   ((200, 200, 200), (70, 70, 70), (110, 110, 110)),
        }
        for i, (nome, v) in enumerate(val_mod.items()):
            cx = xc + (i % 2) * (cw + gap); cy = ycard + (i // 2) * (ch + gap)
            bg, cv, cr = estilos[nome]
            pdf.set_fill_color(*bg); pdf.rect(cx, cy, cw, ch, style="F")
            pdf.set_xy(cx + 2.2, cy + ch * 0.18); pdf.set_font("Rel", "B", 15 if ch >= 15 else 13); pdf.set_text_color(*cv)
            pdf.cell(cw - 3, ch * 0.38, fmt_card(v), align="L")
            pdf.set_xy(cx + 2.2, cy + ch * 0.60); pdf.set_font("Rel", "", 7.2); pdf.set_text_color(*cr)
            pdf.cell(cw - 3, ch * 0.25, nome, align="L")
        return y + h

    y = bloco_custo(y, h_cus)
    y += 3.0

    # ---------------- Principais regiões de compra e fornecimento ----------------
    if modo == "regioes_na_proxima":
        pdf.add_page(); y = TOPO
    y = titulo_secao("REGIOES", y)

    w_mapa = 86.0
    graf_mapa("g_mapa.jpg", w_mapa, h_reg)
    pdf.image("g_mapa.jpg", x=X0, y=y, w=w_mapa, h=h_reg)

    xr = X0 + w_mapa + 4; wr = X0 + LARG - xr
    pdf.set_xy(xr, y); pdf.set_font("Rel", "B", 6.4); pdf.set_text_color(*TXT)
    pdf.cell(wr - 30, 5, "Fornecedor"); pdf.cell(30, 5, "Custo Logístico", align="R")
    yf = y + 5; pdf.set_draw_color(*AZUL); pdf.set_line_width(0.35); pdf.line(xr, yf, xr + wr, yf); yf += 0.4
    alt_f = 3.25
    for i, (_, rf) in enumerate(df_forn.iterrows()):
        if i % 2 == 0: pdf.set_fill_color(240, 240, 240); pdf.rect(xr, yf, wr, alt_f, style="F")
        pdf.set_xy(xr, yf); pdf.set_font("Rel", "", 5.4); pdf.set_text_color(*TXT)
        nome = str(rf["RAZAO_REMET"])
        while pdf.get_string_width(nome) > wr - 32 and len(nome) > 4: nome = nome[:-4] + "..."
        pdf.cell(wr - 30, alt_f, nome); pdf.cell(30, alt_f, fmt_br(rf["TOTAL_FRETE"]), align="R")
        yf += alt_f
    pdf.set_draw_color(*AZUL); pdf.line(xr, yf, xr + wr, yf)
    pdf.set_xy(xr, yf); pdf.set_font("Rel", "B", 5.8)
    pdf.cell(wr - 30, 4.2, "Total"); pdf.cell(30, 4.2, fmt_br(total_fat), align="R")
    yf += 4.2 + 2.5

    h_bar = y + h_reg - yf
    w_reg = wr * 0.44; w_cid = wr - w_reg
    graf_barras_h("g_regiao.png", df_reg, "UF", "Custos Logísticos por Região", w_reg, h_bar, 8)
    graf_barras_h("g_cidade.png", df_cid, "Cidade", "Custos Logísticos por Cidade", w_cid, h_bar, 25)
    pdf.image("g_regiao.png", x=xr, y=yf, w=w_reg, h=h_bar)
    pdf.image("g_cidade.png", x=xr + w_reg, y=yf, w=w_cid, h=h_bar)

    pdf.output(arq_pdf)
    return pdf.page_no()

# ---------- Página única contínua (formato da supervisão): uma página da largura do A4 que cresce conforme as unidades ----------
MARGEM_RODAPE = 297 - ROD_Y - ROD_H        # espaço abaixo do rodapé no fundo original

class RelatorioContinuo(RelatorioPDF):
    def footer(self):
        self.image("_rodape.png", x=0, y=self.h - MARGEM_RODAPE - ROD_H, w=210, h=ROD_H)

H_MENSAL_C, ALT_U_C, H_CUSTO_C, H_REG_C = 58.0, 4.1, 64.0, 125.0

def _desenhar_continuo(pdf):
    def titulo_secao(nome, y):
        img, x, w, h = TITULOS[nome]
        pdf.image(img, x=x, y=y, w=w, h=h)
        return y + h + 4.0

    def cabecalho_tabela(cols, y, alt=5.4):
        pdf.set_xy(X0, y); pdf.set_fill_color(*VERM); pdf.set_text_color(255, 255, 255); pdf.set_font("Rel", "B", 6.0)
        for nome, lg, _ in cols: pdf.cell(lg, alt, " " + nome, align="L", fill=True)
        y += alt
        pdf.set_draw_color(*AZUL); pdf.set_line_width(0.35); pdf.line(X0, y, X0 + LARG, y)
        return y + 0.3

    def linha_tabela(cols, vals, y, alt, negrito=False, total=False):
        pdf.set_xy(X0, y); pdf.set_text_color(*TXT); pdf.set_font("Rel", "B" if negrito else "", 6.0)
        for (_, lg, al), v in zip(cols, vals):
            v = str(v)
            while pdf.get_string_width(v) > lg - 2 and len(v) > 4: v = v[:-4] + "..."
            pdf.cell(lg, alt, v, align=al)
        if total:
            pdf.set_draw_color(*AZUL); pdf.set_line_width(0.35); pdf.line(X0, y, X0 + LARG, y)
        else:
            pdf.set_draw_color(*LINHA); pdf.set_line_width(0.15); pdf.line(X0, y + alt, X0 + LARG, y + alt)
        return y + alt

    prazo_txt = lambda p: "" if pd.isna(p) else fmt_br(p)

    y = titulo_secao("GLOBAIS", TOPO)
    cols1 = [("Ano", 11, "L"), ("Mês", 21, "L"), ("Faturamento", 24, "R"), ("PESO", 24, "R"), ("Qtde. Operações", 21, "R"),
             ("Valor de NF", 30, "L"), ("Peso KG", 16, "R"), ("% sobre NF", 17, "R"), ("Média de Entrega (Dias úteis)", 30, "R")]
    y = cabecalho_tabela(cols1, y)
    for _, r in df_global.iterrows():
        y = linha_tabela(cols1, [r["ANO"], r["MES_NOME"], fmt_br(r["Fat"]), fmt_br(r["Peso"]), int(r["Ops"]), f"R$ {fmt_br(r['NF'])}",
                                 fmt_br(r["PesoKG"]), f"{fmt_br(r['PctNF'])}%", prazo_txt(r["Prazo"])], y, 4.3)
    y = linha_tabela(cols1, ["Total", "", fmt_br(total_fat), fmt_br(total_peso), total_ops, f"R$ {fmt_br(total_nf)}",
                             fmt_br(peso_kg_tot), f"{fmt_br(pct_nf_tot)}%", prazo_txt(prazo_tot)], y, 4.6, negrito=True, total=True)
    cols2 = [("Unidade", 40, "L"), ("Faturamento", 23, "R"), ("Peso", 23, "R"), ("Qtde. Operações", 20, "R"), ("Valor de NF", 27, "L"),
             ("Peso KG", 16, "R"), ("% NF", 16, "R"), ("Média de Entrega (Dias úteis)", 29, "R")]

    graf_mensal("g_mensal.png", LARG, H_MENSAL_C)
    y += 5; pdf.image("g_mensal.png", x=X0, y=y, w=LARG, h=H_MENSAL_C); y += H_MENSAL_C + 6

    y = titulo_secao("UNIDADE", y)
    y = cabecalho_tabela(cols2, y)
    for _, r in df_unidade.iterrows():
        y = linha_tabela(cols2, [r["Unidade"], fmt_br(r["Fat"]), fmt_br(r["Peso"]), int(r["Ops"]), f"R$ {fmt_br(r['NF'])}",
                                 fmt_br(r["PesoKG"]), f"{fmt_br(r['PctNF'])}%", prazo_txt(r["Prazo"])], y, ALT_U_C)
    y = linha_tabela(cols2, ["Total", fmt_br(total_fat), fmt_br(total_peso), total_ops, f"R$ {fmt_br(total_nf)}",
                             fmt_br(peso_kg_tot), f"{fmt_br(pct_nf_tot)}%", prazo_txt(prazo_tot)], y, 4.6, negrito=True, total=True)
    y += 6.0

    # ---------------- Custo & Peso por unidade + Custos por modalidade ----------------
    def bloco_custo(y, h):
        w_graf = 118.0
        graf_unidade("g_unidade.png", w_graf, h)
        pdf.image("g_unidade.png", x=X0, y=y, w=w_graf, h=h)
        xc = X0 + w_graf + 3; wc = X0 + LARG - xc
        pdf.set_xy(xc, y + 0.3); pdf.set_font("Rel", "B", 7.6); pdf.set_text_color(*TXT)
        pdf.cell(wc, 4, "Custos por Modalidade", align="C")
        ycard = y + 7.0; gap = 1.2
        cw = (wc - gap) / 2; ch = min((h - 7.0 - 9.0 - gap) / 2, 30)
        estilos = {  # fundo, cor do valor, cor do rótulo
            "Fracionados":  ((230, 230, 230), (37, 36, 35), (96, 94, 92)),
            "Lotações":     ((62, 73, 84), (255, 255, 255), (235, 235, 235)),
            "Emergenciais": (RGB_DESTAQUE, (255, 255, 255), (235, 240, 245)),
            "Excedentes":   ((200, 200, 200), (70, 70, 70), (110, 110, 110)),
        }
        for i, (nome, v) in enumerate(val_mod.items()):
            cx = xc + (i % 2) * (cw + gap); cy = ycard + (i // 2) * (ch + gap)
            bg, cv, cr = estilos[nome]
            pdf.set_fill_color(*bg); pdf.rect(cx, cy, cw, ch, style="F")
            pdf.set_xy(cx + 2.2, cy + ch * 0.18); pdf.set_font("Rel", "B", 15 if ch >= 15 else 13); pdf.set_text_color(*cv)
            pdf.cell(cw - 3, ch * 0.38, fmt_card(v), align="L")
            pdf.set_xy(cx + 2.2, cy + ch * 0.60); pdf.set_font("Rel", "", 7.2); pdf.set_text_color(*cr)
            pdf.cell(cw - 3, ch * 0.25, nome, align="L")
        return y + h

    y = bloco_custo(y, H_CUSTO_C) + 6.0

    # ---------------- Principais regiões de compra e fornecimento ----------------
    y = titulo_secao("REGIOES", y)
    h_reg = H_REG_C
    w_mapa = 86.0
    graf_mapa("g_mapa.jpg", w_mapa, h_reg)
    pdf.image("g_mapa.jpg", x=X0, y=y, w=w_mapa, h=h_reg)

    xr = X0 + w_mapa + 4; wr = X0 + LARG - xr
    pdf.set_xy(xr, y); pdf.set_font("Rel", "B", 6.4); pdf.set_text_color(*TXT)
    pdf.cell(wr - 30, 5, "Fornecedor"); pdf.cell(30, 5, "Custo Logístico", align="R")
    yf = y + 5; pdf.set_draw_color(*AZUL); pdf.set_line_width(0.35); pdf.line(xr, yf, xr + wr, yf); yf += 0.4
    alt_f = 3.25
    for i, (_, rf) in enumerate(df_forn.iterrows()):
        if i % 2 == 0: pdf.set_fill_color(240, 240, 240); pdf.rect(xr, yf, wr, alt_f, style="F")
        pdf.set_xy(xr, yf); pdf.set_font("Rel", "", 5.4); pdf.set_text_color(*TXT)
        nome = str(rf["RAZAO_REMET"])
        while pdf.get_string_width(nome) > wr - 32 and len(nome) > 4: nome = nome[:-4] + "..."
        pdf.cell(wr - 30, alt_f, nome); pdf.cell(30, alt_f, fmt_br(rf["TOTAL_FRETE"]), align="R")
        yf += alt_f
    pdf.set_draw_color(*AZUL); pdf.line(xr, yf, xr + wr, yf)
    pdf.set_xy(xr, yf); pdf.set_font("Rel", "B", 5.8)
    pdf.cell(wr - 30, 4.2, "Total"); pdf.cell(30, 4.2, fmt_br(total_fat), align="R")
    yf += 4.2 + 2.5

    h_bar = y + h_reg - yf
    w_reg = wr * 0.44; w_cid = wr - w_reg
    graf_barras_h("g_regiao.png", df_reg, "UF", "Custos Logísticos por Região", w_reg, h_bar, 8)
    graf_barras_h("g_cidade.png", df_cid, "Cidade", "Custos Logísticos por Cidade", w_cid, h_bar, 25)
    pdf.image("g_regiao.png", x=xr, y=yf, w=w_reg, h=h_bar)
    pdf.image("g_cidade.png", x=xr + w_reg, y=yf, w=w_cid, h=h_bar)

    return y + h_reg

def gerar_pdf_continuo(nome_cliente, sub_cliente, arq_pdf):
    global ROTULO
    ROTULO = f"{nome_cliente} I {DATA_INI} A {DATA_FIM}"
    preparar(sub_cliente)
    def novo(altura):
        p = RelatorioContinuo(orientation="P", unit="mm", format=(210, altura))
        p.add_font("Rel", "", FONTE_REG); p.add_font("Rel", "B", FONTE_BOLD)
        p.set_auto_page_break(False); p.set_margins(0, 0, 0); p.c_margin = 1.0
        p.add_page(); return p
    fim = _desenhar_continuo(novo(5000))                 # 1ª passada: mede a altura
    altura = fim + 6 + ROD_H + MARGEM_RODAPE
    pdf = novo(altura)
    _desenhar_continuo(pdf)
    pdf.output(arq_pdf)
    return round(altura)

print("✅ Funções do PDF prontas | formato:", FORMATO)


# ============================================================
# 5) GERAR TODOS OS RELATÓRIOS + ESPECIAIS E BAIXAR EM .ZIP
# ============================================================
import zipfile, shutil, time
PASTA = f"Relatorios_{DATA_INI[3:5]}-{DATA_FIM[3:5]}_{DATA_FIM[6:]}"
shutil.rmtree(PASTA, ignore_errors=True); os.makedirs(PASTA)

def nome_arquivo(nome):
    limpo = re.sub(r'[\\/:*?"<>|]+', "-", nome)
    limpo = re.sub(r"\s+", " ", limpo).strip(" -")
    return os.path.join(PASTA, f"Performance_{limpo}.pdf")

feitos, erros, t0 = [], [], time.time()
fila = [(g, df[df["CLIENTE_UNIFICADO"] == g].copy()) for g in grupos]
for cli, unid in ESPECIAIS:
    base_cli = df[df["CLIENTE_UNIFICADO"] == limpar_cliente(cli)]
    fila.append((f"{limpar_cliente(cli)} - {unid.upper()}", base_cli[base_cli["UNIDADE"] == unid.upper()].copy()))

for i, (nome, dados) in enumerate(fila, 1):
    if dados.empty:
        print(f"[{i}/{len(fila)}] {nome}: sem movimento no período, pulei"); continue
    try:
        arq = nome_arquivo(nome)
        if FORMATO.upper().startswith("A4"):
            tam = f"{gerar_pdf(nome, dados, arq)} pág."
        else:
            tam = f"1 pág. ({gerar_pdf_continuo(nome, dados, arq)} mm)"
        aviso = f" | ⚠️ {fmt_br(sem_mod)} sem modalidade" if abs(sem_mod) > 0.01 else ""
        print(f"[{i}/{len(fila)}] ✅ {nome}: {tam} | {len(dados)} operações | {fmt_br(total_fat)}{aviso}")
        feitos.append(arq)
    except Exception as e:
        print(f"[{i}/{len(fila)}] ❌ {nome}: {e}"); erros.append((nome, str(e)))

arq_zip = PASTA + ".zip"
with zipfile.ZipFile(arq_zip, "w", zipfile.ZIP_DEFLATED) as z:
    for f in feitos: z.write(f, os.path.basename(f))
print(f"\n✅ {len(feitos)} PDFs gerados em {time.time() - t0:.0f}s -> {arq_zip}" + (f" | ❌ {len(erros)} com erro" if erros else ""))
try:
    from google.colab import files
    files.download(arq_zip)
except ImportError:
    pass
