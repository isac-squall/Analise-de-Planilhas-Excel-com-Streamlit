# Analisador de Planilhas com Qualidade de Dados

Aplicação Streamlit para ingerir arquivos Excel/CSV, validar e transformar os
dados com Python, visualizar KPIs e, opcionalmente, persistir o pipeline em SQL
Server.

## Arquitetura

```text
Excel / CSV --> Leitura e seleção de aba/cabeçalho (index.py)
                    |
                    +--> raw.records       valores antes da limpeza
                    |
                    +--> Validação e transformação em Python (pipeline.py)
                             required columns, nulos, duplicidades, tipos e datas
                                  |
                                  +--> staging.records   dados limpos e tipados
                                           |
                                           +-- SQL INSERT SELECT --> treated.records
                                                                    treated.kpi_summary

control.pipeline_runs / control.validation_issues
logs/pipeline.log
```

As tabelas SQL usam uma estrutura JSON estável para aceitar planilhas com
colunas diferentes sem recriar tabelas a cada arquivo. Cada execução recebe um
`run_id`; a cópia da staging para treated e o registro de KPIs são executados
em SQL Server na mesma transação. As regras e conversões configuradas pelo
usuário são aplicadas em Python antes da persistência. A tabela de KPIs agrega
contagem de registros, valores nulos, linhas duplicadas e erros de validação.

## Executar localmente

Requer Python 3.10+.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run index.py
```

O upload, validação, transformações, relatórios CSV e dashboards funcionam sem
SQL Server. No painel lateral, informe as colunas obrigatórias separadas por
vírgula e selecione as colunas que devem ser tratadas como datas ou números.
Datas são interpretadas no formato dia/mês/ano.

## SQL Server (opcional)

1. Instale o Microsoft ODBC Driver for SQL Server apropriado ao sistema.
2. Configure `SQLSERVER_CONNECTION_STRING` no ambiente onde o Streamlit roda.
   Use [.env.example](.env.example) apenas como modelo; não armazene credenciais
   reais no repositório.
3. Inicie o app, carregue e valide uma planilha sem erros de tipo e clique em
   **Persistir pipeline no SQL Server**.

O usuário SQL precisa de permissões para criar schemas/tabelas e inserir dados.
As tabelas são criadas automaticamente nos schemas `raw`, `staging`, `treated`
e `control`. Registros inválidos bloqueiam a persistência; avisos de nulos e
duplicidades ficam no relatório e podem ser persistidos.

## Testes

```powershell
python -m pytest
```

Os testes cobrem validação e transformação sem exigir acesso a um servidor
SQL. Uma execução contra SQL Server deve ser validada no ambiente configurado.
