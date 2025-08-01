import win32com.client as win32
import pandas as pd
import os

caminho = os.getcwd()

tabela = pd.read_excel("base_clientes.xlsx")

clientes = tabela["Cliente"].unique()

outlook = win32.Dispatch("outlook.application")

for cliente in clientes:
    tabela_cliente = tabela[tabela["Cliente"]==cliente]
    valor_total = tabela_cliente["Valor Total"].sum()

    nome_arquivo = f"Relatorio_{cliente}.xlsx"
    tabela_cliente.to_excel(nome_arquivo, index=False)

    email = outlook.CreateItem(0)
    email.To = f"delabonetacoder+{cliente.lower().replace(' ', '')}@gmail.com"
    email.Subject = f"Relatório {cliente}"
    email.Body = f"""
Olá {cliente},

Segue em anexo o relatório completo.
Valor Total: R${valor_total}

Att.,
Alexandre Delaboneta
"""
    email.Attachments.Add(os.path.join(caminho, nome_arquivo))
    email.Send()