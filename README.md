# Pedidos da Metalúrgica Streamlit

Aplicação educacional em Python para automatizar a entrada de pedidos de uma metalúrgica e acompanhar os dados em um painel web com Streamlit.

O projeto é composto por dois componentes:

- **Robô da planilha** (`automacao.py`): cria backups, valida e importa pedidos novos, gera alertas e produz relatórios.
- **Painel web** (`painel.py`): apresenta indicadores, gráficos e tabelas a partir da planilha de pedidos.

> **Estado atual:** este repositório contém os exercícios divididos em 11 passos. Algumas funções estão preparadas com comentários e testes, mas ainda possuem trechos a serem implementados. Consulte `LEIAME.md` para seguir a atividade passo a passo.

## Estrutura do projeto

| Arquivo | Descrição |
| --- | --- |
| `automacao.py` | Robô de automação da planilha e geração de relatórios. |
| `painel.py` | Interface interativa desenvolvida com Streamlit. |
| `gerar_pedidos.py` | Recria os dados iniciais de `pedidos.xlsx` e `novos_pedidos.csv`. |
| `pedidos.xlsx` | Planilha oficial com o cadastro dos pedidos. |
| `novos_pedidos.csv` | Caixa de entrada de pedidos enviados por terceiros. |
| `.streamlit/config.toml` | Configurações de tema e uso de dados do Streamlit. |
| `LEIAME.md` | Guia detalhado da atividade em português. |

## Recursos

- Geração de uma planilha inicial com 90 pedidos.
- Importação de pedidos por CSV, com validação de número, peça, quantidade e prazo.
- Backup automático da planilha em formato ZIP.
- Identificação de pedidos atrasados e com prazo próximo.
- Geração de relatório em Excel separado da planilha oficial.
- Painel com filtros por cliente e situação, indicadores, gráficos e tabelas.

## Pré-requisitos

- Python 3.10 ou superior
- Pip

Bibliotecas utilizadas:

- Streamlit
- Pandas
- OpenPyXL

## Instalação

Clone o repositório e acesse a pasta do projeto:

```bash
git clone https://github.com/magnusWHT/pedidos_metalurgica_streamlit.git
cd pedidos_metalurgica_streamlit
```

Crie e ative um ambiente virtual:

```bash
python -m venv .venv
```

Linux/macOS:

```bash
source .venv/bin/bin/activate
```

Windows:

```powershell
.venv\Scripts\Activate.ps1
```

Instale as dependências:

```bash
python -m pip install --upgrade pip
python -m pip install streamlit pandas openpyxl
```

## Dados iniciais

Para criar ou restaurar a planilha e o arquivo de novos pedidos:

```bash
python gerar_pedidos.py
```

Esse comando recria `pedidos.xlsx` com dados atuais e restaura `novos_pedidos.csv` com seis pedidos de exemplo.

## Executando o robô

Feche o Excel antes de alterar a planilha oficial e execute:

```bash
python automacao.py
```

O robô executa, em sequência, os passos preparados no arquivo:

1. cria um backup;
2. valida os pedidos novos;
3. importa os pedidos válidos;
4. lê os dados da planilha;
5. mostra pedidos atrasados e próximos do prazo;
6. gera um relatório em Excel.

Os arquivos gerados são organizados nas pastas `backups/`, `processados/` e `relatorios/` à medida que as etapas correspondentes são implementadas.

## Executando o painel

Em um terminal, dentro da pasta do projeto:

```bash
python -m streamlit run painel.py
```

O painel ficará disponível em:

```text
http://localhost:8501
```

Na primeira execução, pressione Enter caso o Streamlit solicite um e-mail. Use `Ctrl+C` no terminal para encerrar o servidor.

## Desenvolvimento passo a passo

- Os passos **1 a 6** estão em `automacao.py`.
- Os passos **7 a 11** estão em `painel.py`.
- As instruções completas e os testes de cada etapa estão em `LEIAME.md`.
- Ao salvar uma alteração no painel, use **Rerun**, no canto superior direito, para atualizar a página.

Para retornar ao estado inicial do projeto a qualquer momento:

```bash
python gerar_pedidos.py
```

## Observações

- Não edite `novos_pedidos.csv` pelo Excel, pois o aplicativo pode alterar a codificação dos acentos.
- O arquivo `pedidos.xlsx` deve permanecer fechado enquanto o robô o modifica.
- O painel realiza apenas consultas aos dados; as alterações são feitas pelo robô.

## Licença

Nenhuma licença foi especificada neste repositório.