# AutoDash

Esta pasta contém dois agentes de dashboard para a planilha de BI/Curva ABC da Conta 1.

## AutoDash - Diario

Lê por padrão as planilhas da Conta 1 e Conta 2 e gera um dashboard HTML consolidado com:

- KPIs principais de faturamento, vendas e ticket médio;
- margem de contribuição;
- gráfico de faturamento diário consolidado;
- resumo por conta;
- comparação dos últimos 7 dias contra os 7 dias anteriores;
- insights sobre queda ou alta de faturamento, ticket, margem, concentração de receita e anúncios de atenção.

Para gerar:

```powershell
python ".\AutoDash - Diario.py"
```

Arquivo gerado:

```text
DashBoard - Diario.html
```

## AutoDash - Semanal

Gera um dashboard HTML resumido dos últimos 7 dias, pensado para rodar toda segunda-feira e sobrescrever sempre o mesmo arquivo.

Para gerar:

```powershell
python ".\AutoDash - Semanal.py"
```

Arquivo fixo gerado:

```text
dashboard_semanal.html
```

Esse arquivo deve manter sempre o mesmo nome e caminho para o Power Automate enviar o link no Teams.

## Usar outra planilha

Para usar outra planilha:

```powershell
python ".\AutoDash - Diario.py" --input "C:\caminho\conta1.xlsx" --input "C:\caminho\conta2.xlsx" --output "meu_dashboard.html"
python ".\AutoDash - Semanal.py" --input "C:\caminho\arquivo.xlsx" --output "dashboard_semanal.html"
```

## Observação

Os agentes usam somente biblioteca padrão do Python. `pandas` e `openpyxl` já foram instalados neste ambiente para próximas evoluções, mas não são necessários para rodar a versão atual.

Dashboards gerados:

```text
C:\Users\smart\OneDrive\Documentos\chief of staff\agente-dashboard-excel\DashBoard - Diario.html
C:\Users\smart\OneDrive\Documentos\chief of staff\agente-dashboard-excel\dashboard_semanal.html
```
