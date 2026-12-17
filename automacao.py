"""Robô da planilha de pedidos da Metalúrgica Faísca.

Rode com:   python automacao.py
Rode SEMPRE que terminar um passo, para testar. O robô avisa o que ainda falta.

ORDEM DE TRABALHO (faça um passo de cada vez, nesta ordem):
  PASSO 1  fazer_backup()        guarda uma cópia da planilha num ZIP
  PASSO 2  motivo_da_recusa()    confere se um pedido novo está certo
  PASSO 3  importar_novos()      coloca na planilha os pedidos novos que estão certos
  PASSO 4  ler_pedidos()         lê a planilha com o pandas
  PASSO 5  mostrar_alertas()     mostra os pedidos atrasados e os que vencem logo
  PASSO 6  gerar_relatorio()     cria o relatório do dia em Excel
  Depois do PASSO 6, continue no painel.py (PASSOS 7 a 11).

Errou e bagunçou a planilha? Rode  python gerar_pedidos.py  e tudo volta ao começo.
"""
import csv
import zipfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Constantes: já estão prontas. Leia para saber o que cada uma guarda.
# ---------------------------------------------------------------------------
PASTA = Path(__file__).parent                # a pasta onde este arquivo está
PLANILHA = PASTA / "pedidos.xlsx"            # o registro oficial de todos os pedidos
NOVOS = PASTA / "novos_pedidos.csv"          # a "caixa de entrada": pedidos que chegaram de fora
AVISO_DIAS = 3                               # quantos dias antes do prazo o robô começa a avisar
PECAS = {                                    # peça: (máquina, preço por peça em R$)
    "Eixo 25 mm": ("TORNO-01", 38.50),
    "Eixo 32 mm": ("TORNO-01", 52.00),
    "Pino guia 10 mm": ("TORNO-02", 6.80),
    "Bucha 40 mm": ("PRENSA-01", 22.00),
    "Flange 80 mm": ("FRESA-01", 95.00),
}


# ===========================================================================
# PASSO 1 de 11 · fazer_backup()
# Antes de mexer na planilha, o robô guarda uma cópia dela.
# ===========================================================================
def fazer_backup():
    """Cria backups/pedidos_AAAA-MM-DD_HHMMSS.zip com o pedidos.xlsx dentro."""
    # 1.1  Guarde em uma variável o caminho da pasta: PASTA / "backups"
    pasta = PASTA / "backups"
    # 1.2  Crie essa pasta, sem dar erro se ela já existir: .mkdir(exist_ok=True)
    pasta.mkdir(exist_ok=True)
    # 1.3  Monte o caminho do ZIP com a data e a hora no nome:
    #   pedidos formatado com  datetime.now():%Y-%m-%d_%H%M%S  e a extensão .zip
    destino = pasta / f'pedidos_{datetime.now():%Y-%m-%d_%H%M%S}.zip'
    # 1.4  Abra o ZIP para escrita com  with zipfile.ZipFile(destino, "w") as arquivo_zip:
    #      e, dentro do with, coloque a planilha:  arquivo_zip.write(PLANILHA, arcname="pedidos.xlsx")
    with zipfile.ZipFile(destino, 'w') as arquivo_zip:
        arquivo_zip.write(PLANILHA, arcname="pedidos.xlsx")
    # 1.5  Mostre na tela:  print("1. Backup criado:", destino.name)
    # TESTE: rode o robô e abra a pasta backups. O ZIP tem a planilha dentro?
    print("1. Backup criado com sucesso!", destino.name)


# ===========================================================================
# PASSO 2 de 11 · motivo_da_recusa(linha, numeros)
# Confere UM pedido do CSV. Faça este passo ANTES do 3: o passo 3 usa esta função.
# ===========================================================================
def motivo_da_recusa(linha, numeros):
    """Devolve o motivo da recusa (um texto), ou None se o pedido está certo.
    linha   -> um dicionário com numero, cliente, peca, quantidade e prazo (tudo texto)
    numeros -> a lista dos números de pedido que já estão na planilha
    """
    if linha["numero"] in numeros:
        return "número já existe"
    if linha["peca"] not in PECAS:
        return "peça desconhecida"
    if not linha["quantidade"].isdigit() or int(linha["quantidade"]) == 0:
        return "quantidade inválida"
    try:
        date.fromisoformat(linha["prazo"])
    except ValueError:
        return "prazo precisa ser AAAA-MM-DD"
    return None


# ===========================================================================
# PASSO 3 de 11 · importar_novos()
# Lê o novos_pedidos.csv e acrescenta na planilha só os pedidos que estão certos.
# ===========================================================================
def importar_novos():
    """Importa os pedidos do CSV para a planilha e guarda o CSV na pasta processados."""
    # 3.1  Se o arquivo NOVOS não existe (.exists()), mostre um aviso e saia da função com return
    # 3.2  Abra a planilha: livro = load_workbook(PLANILHA)  e  aba = livro.active
    # 3.3  Monte a lista dos números que já existem (primeira coluna, a partir da linha 2):
    #      numeros = [linha[0] for linha in aba.iter_rows(min_row=2, values_only=True)]
    # 3.4  Abra o CSV:  with open(NOVOS, encoding="utf-8-sig") as arquivo:
    #      e percorra as linhas:  for linha in csv.DictReader(arquivo, delimiter=";"):
    # 3.5  Para cada linha, chame motivo_da_recusa(linha, numeros) (o PASSO 2).
    #      Se houver motivo: mostre "Recusado ..." e pule para a próxima linha (continue)
    # 3.6  Se estiver certo, pegue a máquina e o preço:  maquina, preco = PECAS[linha["peca"]]
    #      e acrescente a linha na planilha com aba.append([...]), NESTA ORDEM de colunas:
    #      numero, date.today(), cliente, peca, maquina, int(quantidade), preco,
    #      date.fromisoformat(prazo), "aberto", None
    # 3.7  Acrescente o número em numeros (assim o CSV não importa o mesmo pedido duas vezes)
    # 3.8  Depois do for, salve: livro.save(PLANILHA), dentro de um try.
    #      Se der PermissionError: mostre "feche o Excel" e pare o robô com raise SystemExit(1)
    # 3.9  Mova o CSV para a pasta "processados", com data e hora no nome, para nunca importar duas vezes:
    #      NOVOS.rename(pasta / f"novos_pedidos_{datetime.now():%Y-%m-%d_%H%M%S}.csv")
    # TESTE: devem entrar 3 pedidos e ser recusados 3. Abra a planilha no Excel para conferir (e feche!).
    print("PASSO 3 ainda não feito: importar_novos()")      # apague esta linha quando terminar


# ===========================================================================
# PASSO 4 de 11 · ler_pedidos()
# Daqui em diante, quem lê a planilha é o pandas: ele faz contas na tabela inteira de uma vez.
# ===========================================================================
def ler_pedidos():
    """Lê a planilha e devolve a tabela (DataFrame) com a coluna valor_total."""
    # 4.1  pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    # 4.2  Crie a coluna valor_total multiplicando duas colunas:
    #      pedidos["valor_total"] = pedidos["quantidade"] * pedidos["preco_unitario"]
    pedidos["valor_total"] = pedidos["quantidade"] * pedidos["preco_unitario"]
    # 4.3  return pedidos
    # TESTE: troque o return por um print(pedidos.head()) por um momento e veja as 5 primeiras linhas.
    return pedidos                                             # sem tabela, os passos 5 e 6 esperam


# ===========================================================================
# PASSO 5 de 11 · mostrar_alertas(pedidos)
# Avisa os pedidos que ainda não foram entregues e estão com o prazo apertado.
# ===========================================================================
def mostrar_alertas(pedidos):
    """Mostra na tela os pedidos atrasados e os que vencem nos próximos AVISO_DIAS dias."""
    # 5.1  hoje = pd.Timestamp(date.today())   e   limite = hoje + pd.Timedelta(days=AVISO_DIAS)
    hoje = pd.Timestamp(date.today())
    limite = hoje + pd.Timedelta(days=AVISO_DIAS)
    # 5.2  Filtre os pendentes (situacao diferente de "entregue"):
    #      pendentes = pedidos[pedidos["situacao"] != "entregue"]
    pendentes = pedidos[pedidos["situacao"] != "entregue"]
    # 5.3  Atrasados: pendentes com prazo menor que hoje
    atrasados = pendentes[pendentes["prazo"] < hoje]
    # 5.4  Vencendo: pendentes com prazo entre hoje e limite. Junte as duas condições com &
    #      e coloque cada condição entre parênteses
    vencendo = pendentes[(pendentes["prazo"] >= hoje) & (pendentes["prazo"] <= limite)]
    # 5.5  Mostre a quantidade de cada grupo com len() e, se tiver algum, a lista:
    #      print(atrasados[["numero", "cliente", "prazo", "situacao"]].to_string(index=False))
    colunas = ["numero", "cliente", "prazo", "situacao"]

    print(f"Atrasados: {len(atrasados)}")
    if len(atrasados) > 0:
        print(atrasados[colunas].to_string(index=False))
    print(f"Vencem até {AVISO_DIAS} dias: {len(vencendo)}")
    if len(vencendo) > 0:
        print(vencendo[colunas].to_string(index=False))
    # TESTE: confira um dos atrasados na planilha: o prazo já passou mesmo?
    print("PASSO 5 ainda não feito: mostrar_alertas()")


# ===========================================================================
# PASSO 6 de 11 · gerar_relatorio(pedidos)
# Cria uma planilha NOVA com o resumo do dia. A planilha oficial não é alterada.
# ===========================================================================
def gerar_relatorio(pedidos):
    """Cria relatorios/relatorio_AAAA-MM-DD.xlsx com as abas Por cliente e Atrasados."""
    # 6.1  Crie a pasta "relatorios" (como no PASSO 1) e monte o caminho:
    #      destino = pasta / f"relatorio_{date.today()}.xlsx"
    # 6.2  Resumo por cliente, somando duas colunas:
    #      por_cliente = pedidos.groupby("cliente")[["quantidade", "valor_total"]].sum()
    # 6.3  Atrasados: situacao diferente de "entregue" E prazo menor que hoje (como no PASSO 5)
    # 6.4  Grave as duas tabelas, cada uma numa aba:
    #      with pd.ExcelWriter(destino, datetime_format="DD/MM/YYYY") as excel:
    #          por_cliente.to_excel(excel, sheet_name="Por cliente")
    #          atrasados.to_excel(excel, sheet_name="Atrasados", index=False)
    # 6.5  Mostre na tela o nome do relatório criado
    # TESTE: abra o relatório no Excel. As duas abas estão lá?
    print("PASSO 6 ainda não feito: gerar_relatorio()")     # apague esta linha quando terminar


# ---------------------------------------------------------------------------
# O robô chama os passos em ordem. Este trecho já está pronto: NÃO precisa mexer.
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    print("=== Robô de pedidos da Faísca ===")
    fazer_backup()                      # PASSO 1
    importar_novos()                    # PASSO 3 (que usa o PASSO 2)
    pedidos = ler_pedidos()             # PASSO 4
    if pedidos is None:
        print("Os passos 5 e 6 só rodam quando o PASSO 4 estiver pronto.")
    else:
        mostrar_alertas(pedidos)        # PASSO 5
        gerar_relatorio(pedidos)        # PASSO 6
    print("=== Fim. No painel, clique em Recarregar planilha. ===")
