import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

# 1. Ler os dois arquivos
banco = pd.read_csv("extrato_banco.csv")
sistema = pd.read_csv("sistema_interno.csv")

# 2. Cruzar as duas listas pelo id da transação
conc = banco.merge(
    sistema,
    on="id_transacao",
    how="outer",
    suffixes=("_banco", "_sistema"),
    indicator=True
)

# 3. Classificar cada transação
def classificar(linha):
    if linha["_merge"] == "left_only":
        return "SO NO BANCO"
    if linha["_merge"] == "right_only":
        return "SO NO SISTEMA"
    if linha["valor_banco"] == linha["valor_sistema"]:
        return "CONFERIDO"
    return "DIVERGENCIA DE VALOR"

conc["status"] = conc.apply(classificar, axis=1)

# 4. Resumo no terminal
print("\n=== RESUMO DA CONCILIACAO ===")
print(conc["status"].value_counts())

# 5. Remover a coluna tecnica _merge (nao precisa no relatorio final)
conc = conc.drop(columns=["_merge"])

# 6. Salvar em Excel
conc.to_excel("conciliacao.xlsx", index=False)

# 7. Colorir o Excel conforme o status
cores = {
    "CONFERIDO":            "C6EFCE",  # verde
    "DIVERGENCIA DE VALOR": "FFC7CE",  # vermelho
    "SO NO BANCO":          "BDD7EE",  # azul
    "SO NO SISTEMA":        "FFEB9C",  # amarelo
}

wb = load_workbook("conciliacao.xlsx")
ws = wb.active

cabecalho = [c.value for c in ws[1]]
col_status = cabecalho.index("status") + 1

# cabecalho em negrito
for celula in ws[1]:
    celula.font = Font(bold=True)

# pintar cada linha conforme o status
for linha in range(2, ws.max_row + 1):
    status = ws.cell(row=linha, column=col_status).value
    cor = cores.get(status)
    if cor:
        preenchimento = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
        for celula in ws[linha]:
            celula.fill = preenchimento

# 8. Alargar as colunas automaticamente conforme o conteudo
for coluna in ws.columns:
    largura = max(len(str(c.value)) for c in coluna if c.value is not None)
    letra = coluna[0].column_letter
    ws.column_dimensions[letra].width = largura + 3

wb.save("conciliacao.xlsx")

print("\nRelatorio final salvo em conciliacao.xlsx")