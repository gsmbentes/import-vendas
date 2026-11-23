from openpyxl import load_workbook
from datetime import datetime

wb = load_workbook('vendas_exemplo.xlsx')
ws = wb.active

for numero , linha in enumerate(ws.iter_rows(min_row=2,values_only =True),start=2):
    data,produto,quantidade,valor=linha
    
    if not isinstance(quantidade,int):
        print('linha ({}) : quantidade não é um número inteiro!'.format(numero))
        continue    
    
    if quantidade <= 0:
        print('linha ({}): quantidade deve ser maior que zero!'.format(numero))
        continue
    
    if not isinstance(valor, (int, float)):
        print('linha ({}): valor inválido!'.format(numero))
        continue
    
    if not isinstance(data, datetime):
        print('linha ({}): data inválida!'.format(numero))
        continue

    print('{}: {} x {}'.format(produto,quantidade,valor))