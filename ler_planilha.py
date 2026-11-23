from openpyxl import load_workbook
from datetime import datetime


def processar_planilha(caminho):
    wb = load_workbook(caminho)
    ws = wb.active

    erros = []
    vendas_validas = []

    for numero, linha in enumerate(ws.iter_rows(min_row=2, max_col=4, values_only=True), start=2):
        data, produto, quantidade, valor = linha

        if all(c is None for c in linha):
            continue

        if not produto:
            erros.append('linha ({}): produto não informado!'.format(numero))
            continue

        if not isinstance(quantidade, int):
            erros.append('linha ({}): quantidade não é um número inteiro!'.format(numero))
            continue

        if quantidade <= 0:
            erros.append('linha ({}): quantidade deve ser maior que zero!'.format(numero))
            continue

        if isinstance(valor, str):
            try:
                valor = float(valor.replace(',', '.'))
            except ValueError:
                erros.append('linha ({}): valor inválido!'.format(numero))
                continue

        if not isinstance(data, datetime):
            erros.append('linha ({}): data inválida!'.format(numero))
            continue

        vendas_validas.append({
            'data': data,
            'produto': produto,
            'quantidade': quantidade,
            'valor': valor,
        })

    return vendas_validas, erros


vendas, erros = processar_planilha('vendas_exemplo.xlsx')

print('Quantidade de erros', len(erros))
for erro in erros:
    print(erro)

print(f'{len(vendas)} vendas válidas')

print('Vendas Feitas')
for venda in vendas:
    print(f"{venda['produto']}: {venda['quantidade']} x {venda['valor']}")

total = sum(v['quantidade'] * v['valor'] for v in vendas)
print(f'Faturamento total: {total:.2f}')