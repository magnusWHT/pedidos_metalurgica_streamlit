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
    # 7.2  Coluna valor_total = quantidade * preco_unitario (como no PASSO 4)
    # 7.3  Coluna atrasado (True ou False): situacao diferente de "entregue" E prazo menor que hoje
    #      hoje = pd.Timestamp(date.today())
    # 7.4  Coluna mes, para o gráfico por mês:  pedidos["data_pedido"].dt.strftime("%Y-%m")
    # 7.5  POR ÚLTIMO, tire o 00:00:00 das datas, para a tabela ficar limpa:
    #      for coluna in ["data_pedido", "prazo", "entregue_em"]:
    #          pedidos[coluna] = pedidos[coluna].dt.date
    #      (por último porque o 7.3 precisa das datas ainda no formato do pandas)
    # 7.6  return pedidos
    # TESTE: o aviso amarelo some e aparecem os avisos azuis dos próximos passos.
    return None                                             # sem tabela, o painel para aqui


# ===========================================================================
# PASSO 8 de 11 · aplicar_filtros(pedidos)
# ===========================================================================
def aplicar_filtros(pedidos):
    """Desenha os filtros na barra lateral e devolve só os pedidos escolhidos."""
    # 8.1  Caixa de clientes na barra lateral (vazia quer dizer "todos"):
    #      clientes = st.sidebar.multiselect("Clientes", sorted(pedidos["cliente"].unique()), placeholder="Todos")
    # 8.2  Faça o mesmo para "Situação", com a lista ["aberto", "em produção", "entregue"]
    # 8.3  Botão de recarregar:  st.sidebar.button("Recarregar planilha")
    #      (o clique faz o Streamlit rodar o arquivo de novo e ler a planilha outra vez)
    # 8.4  Se algum cliente foi escolhido:  pedidos = pedidos[pedidos["cliente"].isin(clientes)]
    # 8.5  Faça o mesmo para as situações
    # 8.6  return pedidos
    # TESTE: escolha um cliente. Os números e gráficos mudam quando os próximos passos estiverem prontos.
    st.sidebar.info("PASSO 8 ainda não feito: aplicar_filtros()")   # apague esta linha quando terminar
    return pedidos                                          # por enquanto devolve tudo, sem filtrar


# ===========================================================================
# PASSO 9 de 11 · mostrar_numeros(pedidos)
# ===========================================================================
def mostrar_numeros(pedidos):
    """Mostra 4 cartões: Pedidos, Peças, Faturamento (R$) e Atrasados."""
    # 9.1  Divida a linha em 4 colunas:  c1, c2, c3, c4 = st.columns(4)
    # 9.2  c1.metric("Pedidos", len(pedidos))
    # 9.3  c2.metric("Peças", ...)  com a soma da coluna quantidade, convertida com int()
    # 9.4  c3.metric("Faturamento (R$)", ...)  com a soma de valor_total. Para o ponto de milhar:
    #      f"{valor:,.0f}".replace(",", ".")
    # 9.5  c4.metric("Atrasados", ...)  com a soma da coluna atrasado (cada True conta 1), com int()
    # TESTE: sem filtro, devem aparecer 90 pedidos (93 depois que o robô importar os novos).
    st.info("PASSO 9 ainda não feito: mostrar_numeros()")   # apague esta linha quando terminar


# ===========================================================================
# PASSO 10 de 11 · mostrar_graficos(pedidos)
# ===========================================================================
def mostrar_graficos(pedidos):
    """Mostra 3 gráficos de barras: faturamento por mês, peças por cliente e pedidos por situação."""
    # 10.1  Duas colunas lado a lado:  esquerda, direita = st.columns(2)
    # 10.2  Na esquerda: um título com esquerda.subheader("Faturamento por mês (R$)") e o gráfico:
    #       esquerda.bar_chart(pedidos.groupby("mes")["valor_total"].sum())
    # 10.3  Na direita: "Peças por cliente", agrupando por cliente e somando quantidade
    # 10.4  Embaixo, ocupando a largura toda: st.subheader("Pedidos por situação") e
    #       st.bar_chart(pedidos["situacao"].value_counts())
    # TESTE: filtre um cliente na barra lateral. Os gráficos mudam?
    st.info("PASSO 10 ainda não feito: mostrar_graficos()")  # apague esta linha quando terminar


# ===========================================================================
# PASSO 11 de 11 · mostrar_tabelas(pedidos)
# ===========================================================================
def mostrar_tabelas(pedidos):
    """Mostra a tabela dos pedidos atrasados e a tabela com todos os pedidos."""
    # 11.1  st.subheader("Pedidos atrasados")
    # 11.2  Filtre só os atrasados:  atrasados = pedidos[pedidos["atrasado"]]
    # 11.3  Mostre algumas colunas:  st.dataframe(atrasados[["numero", "cliente", "peca",
    #       "quantidade", "prazo", "situacao"]], hide_index=True)
    # 11.4  st.subheader("Todos os pedidos")  e  st.dataframe(pedidos, hide_index=True)
    # TESTE FINAL: rode o robô (python automacao.py) num terminal e clique em
    #              "Recarregar planilha" no painel. Os pedidos novos aparecem?
    st.info("PASSO 11 ainda não feito: mostrar_tabelas()")   # apague esta linha quando terminar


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
