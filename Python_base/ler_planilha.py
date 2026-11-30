from Python_base.importador import processar_planilha

vendas, erros = processar_planilha("vendas_exemplo.xlsx")

print("Quantidade de erros", len(erros))
for erro in erros:
    print(erro)

print(f"{len(vendas)} vendas válidas")

print("Vendas Feitas")
for venda in vendas:
    print(f"{venda['produto']}: {venda['quantidade']} x {venda['valor']}")

total = sum(v["quantidade"] * v["valor"] for v in vendas)
print(f"Faturamento total: {total:.2f}")
