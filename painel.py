"""Painel de pedidos da Metalúrgica Faísca, feito com Streamlit.

Rode com:   python -m streamlit run painel.py
O navegador abre em http://localhost:8501. Deixe o painel aberto enquanto programa:
salve o arquivo e clique em "Rerun" (canto superior direito) para ver a mudança.

ORDEM DE TRABALHO (continua depois do PASSO 6 do automacao.py):
  PASSO 7   carregar_pedidos()    lê a planilha e calcula as colunas novas
  PASSO 8   aplicar_filtros()     filtros de cliente e situação na barra lateral
  PASSO 9   mostrar_numeros()     os 4 números do topo
  PASSO 10  mostrar_graficos()    os 3 gráficos
  PASSO 11  mostrar_tabelas()     a tabela dos atrasados e a de todos os pedidos

O painel só LÊ a planilha. Quem muda os dados é o robô (automacao.py).
"""
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

PLANILHA = Path(__file__).parent / "pedidos.xlsx"


# ===========================================================================
# PASSO 7 de 11 · carregar_pedidos()
# Igual ao PASSO 4 do robô, com mais três colunas calculadas.
# ===========================================================================
def carregar_pedidos():
    """Lê a planilha e devolve a tabela com valor_total, atrasado e mes."""
    # 7.1  pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    pedidos = pd.read_excel(PLANILHA, engine="openpyxl")

    # 7.2  Coluna valor_total = quantidade * preco_unitario
    pedidos["valor_total"] = pedidos["quantidade"] * pedidos["preco_unitario"]

    # 7.3  Coluna atrasado: situação diferente de entregue e prazo menor que hoje
    hoje = pd.Timestamp(date.today())
    pedidos["atrasado"] = (pedidos["situacao"] != "entregue") & (pedidos["prazo"] < hoje)

    # 7.4  Coluna mes para o gráfico por mês
    pedidos["mes"] = pedidos["data_pedido"].dt.strftime("%Y-%m")

    # 7.5  Remove o horário das datas exibidas na tabela
    for coluna in ["data_pedido", "prazo", "entregue_em"]:
        pedidos[coluna] = pedidos[coluna].dt.date

    # 7.6  return pedidos
    return pedidos


# =========================================================================
# PASSO 8 de 11 · aplicar_filtros(pedidos)
# =========================================================================
def aplicar_filtros(pedidos):
    """Desenha os filtros na barra lateral e devolve só os pedidos escolhidos."""
    # 8.1  Caixa de clientes na barra lateral
    clientes = st.sidebar.multiselect(
        "Clientes",
        sorted(pedidos["cliente"].dropna().unique()),
    )

    # 8.2  Caixa de situações
    situacoes = st.sidebar.multiselect(
        "Situação",
        ["aberto", "em produção", "entregue"],
    )

    # 8.3  Botão de recarregar
    st.sidebar.button("Recarregar planilha")

    # 8.4  Filtra pelos clientes escolhidos
    if clientes:
        pedidos = pedidos[pedidos["cliente"].isin(clientes)]

    # 8.5  Filtra pelas situações escolhidas
    if situacoes:
        pedidos = pedidos[pedidos["situacao"].isin(situacoes)]

    # 8.6  return pedidos
    return pedidos


# =========================================================================
# PASSO 9 de 11 · mostrar_numeros(pedidos)
# =========================================================================
def mostrar_numeros(pedidos):
    """Mostra 4 cartões: Pedidos, Peças, Faturamento (R$) e Atrasados."""
    # 9.1  Divide a linha em 4 colunas
    c1, c2, c3, c4 = st.columns(4)

    # 9.2  Total de pedidos
    c1.metric("Pedidos", len(pedidos))

    # 9.3  Total de peças
    c2.metric("Peças", int(pedidos["quantidade"].sum()))

    # 9.4  Faturamento com ponto como separador de milhar
    faturamento = pedidos["valor_total"].sum()
    faturamento_formatado = f"{faturamento:,.0f}".replace(",", ".")
    c3.metric("Faturamento (R$)", faturamento_formatado)

    # 9.5  Total de pedidos atrasados
    c4.metric("Atrasados", int(pedidos["atrasado"].sum()))


# =========================================================================
# PASSO 10 de 11 · mostrar_graficos(pedidos)
# =========================================================================
def mostrar_graficos(pedidos):
    """Mostra 3 gráficos de barras: faturamento por mês, peças por cliente e pedidos por situação."""
    # 10.1  Duas colunas lado a lado
    esquerda, direita = st.columns(2)

    # 10.2  Faturamento por mês
    esquerda.subheader("Faturamento por mês (R$)")
    faturamento_mes = pedidos.groupby("mes", as_index=True)["valor_total"].sum().sort_index()
    esquerda.bar_chart(faturamento_mes)

    # 10.3  Peças por cliente
    direita.subheader("Peças por cliente")
    pecas_cliente = pedidos.groupby("cliente", as_index=True)["quantidade"].sum()
    direita.bar_chart(pecas_cliente)

    # 10.4  Pedidos por situação
    st.subheader("Pedidos por situação")
    st.bar_chart(pedidos["situacao"].value_counts())


# =========================================================================
# PASSO 11 de 11 · mostrar_tabelas(pedidos)
# ==========================================================================
def mostrar_tabelas(pedidos):
    """Mostra a tabela dos pedidos atrasados e a tabela com todos os pedidos."""
    # 11.1  Tabela dos atrasados
    st.subheader("Pedidos atrasados")

    # 11.2  Filtra somente os atrasados
    atrasados = pedidos[pedidos["atrasado"]]

    # 11.3  Mostra as principais colunas
    st.dataframe(
        atrasados[["numero", "cliente", "peca", "quantidade", "prazo", "situacao"]],
        hide_index=True,
    )

    # 11.4  Tabela com todos os pedidos
    st.subheader("Todos os pedidos")
    st.dataframe(pedidos, hide_index=True)


# ---------------------------------------------------------------------------
# O painel chama os passos em ordem. Este trecho já está pronto: NÃO precisa mexer.
# ---------------------------------------------------------------------------
st.set_page_config(page_title="Pedidos Faísca", layout="wide")
st.title("Pedidos da Metalúrgica Faísca - Vinícius")
pedidos = carregar_pedidos()            # PASSO 7
if pedidos is None:
    st.warning("Comece pelo PASSO 7: a função carregar_pedidos() no painel.py.")
    st.stop()
pedidos = aplicar_filtros(pedidos)      # PASSO 8
mostrar_numeros(pedidos)                # PASSO 9
mostrar_graficos(pedidos)               # PASSO 10
mostrar_tabelas(pedidos)                # PASSO 11
