# 📊 Relatório de Performance automatizado

[![Abrir no Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/Marcia-Batista/relatorio-performance-automatizado/blob/main/Relatorio_Performance.ipynb)
![Python](https://img.shields.io/badge/Python-3-blue)
![pandas](https://img.shields.io/badge/pandas-dados-150458)
![Google Colab](https://img.shields.io/badge/Google%20Colab-notebook-F9AB00)

Automação em **Python** que transforma a planilha de faturamento exportada do sistema em **um relatório em PDF para cada cliente**, com tabelas, gráficos e mapa, pronto para enviar.

> ⚠️ **Todos os dados deste repositório são fictícios.** Clientes, fornecedores, valores e o fundo do relatório foram criados só para demonstração. Nenhum dado real de empresa ou cliente está aqui.

![Exemplo do relatório gerado](docs/imagens/topo_relatorio.png)

---

## 🧩 O problema

Todo começo de mês eu precisava montar o **Relatório de Performance trimestral** de cada cliente de uma transportadora: faturamento, peso, quantidade de operações, valor de NF, prazo médio de entrega, custos por modalidade e principais regiões de compra.

O processo era manual, cliente por cliente: filtrar a base, conferir os números, montar gráficos e tabelas e exportar o PDF. Com dezenas de clientes, isso levava **cerca de 2 dias de trabalho** e tinha risco de erro de digitação ou de filtro.

## 💡 A solução

Um notebook no **Google Colab** que:

1. **Lê a base** (`BASE_CONSOLIDADA*.xlsx`) e entende números e datas em vários formatos (`1.234,50`, `R$ 1.234,50`, data do Excel, `31/12/2026`...).
2. **Escolhe o período sozinho**: os 3 últimos meses fechados (rodando em dezembro, gera setembro a novembro). Também dá para fixar as datas.
3. **Junta variações do mesmo cliente** (ex.: `CLIENTE ALFA` e `CLIENTE ALFA - COMODITIES #` viram um relatório só).
4. **Calcula os indicadores** com as mesmas regras do relatório manual:
   - prazo de entrega em **dias úteis** (equivalente ao `NETWORKDAYS` do Excel/Power BI);
   - custo por kg e % do frete sobre o valor da NF;
   - custos por **modalidade** (Fracionados, Lotações, Emergenciais, Excedentes) a partir de um mapa configurável;
   - arredondamento igual ao do BI, para os números baterem centavo por centavo.
5. **Gera os gráficos** (matplotlib) e um **mapa do Brasil** desenhado com dados públicos (Natural Earth e IBGE), sem precisar de chave de API.
6. **Monta o PDF** (fpdf2) em **uma página contínua que cresce conforme o número de unidades** do cliente, de 1 a 60+ unidades, sem espaços vazios. Também existe o modo **A4** com várias folhas.
7. Gera **relatórios especiais** (ex.: só uma unidade de um cliente) e baixa tudo num **.zip**.

O visual vem de uma **imagem de fundo** (cabeçalho, títulos das seções e rodapé). O código recorta cada parte sozinho, então basta trocar a imagem pela identidade visual de qualquer empresa.

## 🚀 Resultado

| | Antes | Depois |
|---|---|---|
| Tempo para gerar os relatórios do mês | **~2 dias** | **~30 minutos** (incluindo conferência) |
| Como era feito | Manual, cliente por cliente | Automático, todos os clientes de uma vez |
| Risco de erro | Filtros e digitação manuais | Mesmas regras aplicadas em todos |

O formato de página única foi **aprovado pela supervisão** e os números foram **validados contra os relatórios manuais**.

![Execução no Colab](docs/imagens/execucao_colab.png)

## 🖼️ Exemplo de relatório

| Relatório completo (página única) | Gráficos, modalidades e mapa |
|---|---|
| ![Relatório completo](docs/imagens/relatorio_completo.png) | ![Gráficos e mapa](docs/imagens/graficos_e_mapa.png) |

PDFs de exemplo (dados fictícios): [CLIENTE ALFA](exemplos/Performance_CLIENTE_ALFA_exemplo.pdf) (24 unidades) e [CLIENTE GAMA](exemplos/Performance_CLIENTE_GAMA_exemplo.pdf) (3 unidades).

## 🛠️ Tecnologias

- **Python 3** no **Google Colab**
- **pandas / NumPy**: leitura do Excel, limpeza e cálculos
- **matplotlib**: gráficos e mapa
- **fpdf2**: montagem do PDF
- **Pillow**: leitura e recorte da imagem de fundo
- Dados geográficos públicos: **Natural Earth** e **IBGE**

## ▶️ Como rodar no Google Colab

**Para testar com dados fictícios (1 minuto):**

1. Clique no botão **Abrir no Colab** lá em cima (ou abra o arquivo `Relatorio_Performance.ipynb` no Colab).
2. Menu **Ambiente de execução > Executar tudo**.
3. A célula 0 cria uma base fictícia e um fundo genérico; no final o Colab baixa um `.zip` com os PDFs.

**Para usar com a sua base:**

1. Abra o notebook no Colab e **pule a célula 0**.
2. No painel de arquivos (ícone de pasta à esquerda), suba a sua `BASE_CONSOLIDADA*.xlsx` e o seu `fundo_a4*.png` e **espere o upload terminar**.
3. Ajuste a **célula 1** se precisar (clientes, período, relatórios especiais, modalidades, cor).
4. Rode as células 1 a 5.

## ⚙️ Configuração (célula 1)

| Opção | O que faz |
|---|---|
| `CLIENTES` | `[]` gera todos; ou uma lista com os clientes desejados |
| `ESPECIAIS` | relatórios só de uma unidade de um cliente, ex.: `[("CLIENTE BETA", "CUIABÁ")]` |
| `DATA_INI` / `DATA_FIM` | `None` = últimos 3 meses fechados; ou datas fixas `"01/08/2026"` |
| `FORMATO` | `"PAGINA_UNICA"` (página contínua) ou `"A4"` |
| `MODALIDADES` | qual modalidade cada classificação representa (ou `"FORA"` para excluir) |
| `COR_DESTAQUE` | cor das tabelas e destaques |

### Colunas esperadas na base

`DATA EMISSÃO`, `ENTREGA`, `COLETA`, `GRUPO_CLIENTE`, `MUNICIPIO_PAG` (unidade), `RAZAO_REMET`, `MUNICIPIO_REMET`, `ESTADO_REMET`, `CLASSIFICACAO`, `PESO`, `TOTAL_FRETE`, `VALOR_NF`.
Veja um exemplo em [`dados_exemplo/BASE_CONSOLIDADA_EXEMPLO.xlsx`](dados_exemplo/BASE_CONSOLIDADA_EXEMPLO.xlsx).

## 📁 Estrutura do repositório

```
├── Relatorio_Performance.ipynb      # notebook principal (Colab)
├── relatorio_performance.py         # o mesmo código em um arquivo .py
├── scripts/
│   ├── gerar_base_ficticia.py       # cria a base de exemplo
│   └── criar_fundo_generico.py      # cria o fundo de exemplo
├── assets/fundo_a4_exemplo.png      # fundo genérico
├── dados_exemplo/                   # base fictícia
├── exemplos/                        # PDFs gerados com dados fictícios
└── docs/imagens/                    # prints usados neste README
```

## 💻 Rodar no computador (opcional)

```bash
pip install -r requirements.txt
python scripts/gerar_base_ficticia.py
python scripts/criar_fundo_generico.py
cp dados_exemplo/BASE_CONSOLIDADA_EXEMPLO.xlsx assets/fundo_a4_exemplo.png .
python relatorio_performance.py
```

---

Feito por **Márcia Batista** · Projeto de automação desenvolvido no trabalho e adaptado com dados fictícios para portfólio.
