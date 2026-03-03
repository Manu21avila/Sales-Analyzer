import pandas as pd

# ===============================
# SALES ANALYZER - by Emanuelle
# ===============================

arquivo = "vendas.xlsx"
saida = "relatorio_vendas.xlsx"

try:
    # Ler dados
    df = pd.read_excel(arquivo)

    print("\n===== DATA PREVIEW =====")
    print(df.head())

    # Total vendido
    total = df["Valor"].sum()

    # Agrupamento por produto
    resumo_produto = df.groupby("Produto")["Valor"].sum()

    print("\nTotal vendido:", total)
    print("\nResumo por produto:")
    print(resumo_produto)

    # Gerar relatório Excel
    with pd.ExcelWriter(saida) as writer:
        df.to_excel(writer, sheet_name="Dados Originais", index=False)
        resumo_produto.to_excel(writer, sheet_name="Resumo")

    print("\nRelatório gerado com sucesso:", saida)

except Exception as e:
    print("Erro:", e)
