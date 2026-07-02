# RPA de Conciliacao Bancaria

Robo de automacao (RPA) em Python que concilia o extrato do banco com o sistema
interno da empresa, apontando divergencias e transacoes nao registradas.

## O que ele faz

Le dois arquivos (extrato_banco.csv e sistema_interno.csv), cruza as transacoes e
classifica cada uma como CONFERIDO, DIVERGENCIA DE VALOR, SO NO BANCO ou SO NO SISTEMA.
Ao final gera um relatorio conciliacao.xlsx com as linhas coloridas por status.

## Tecnologias

- Python
- pandas (cruzamento dos dados)
- openpyxl (relatorio Excel formatado)

## Como rodar

python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install pandas openpyxl
python robo.py

## Exemplo de saida

CONFERIDO               4
DIVERGENCIA DE VALOR    1
SO NO BANCO             1
SO NO SISTEMA           1

Projeto desenvolvido para fins de estudo e portfolio.
