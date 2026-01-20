#base para envio de emails em massa

import win32com.client as win32
import pandas as pd
import os

caminho_planilha = 'dados.xlsx'
dados = pd.read_excel(caminho_planilha)
caminho_recibo = r''  # Caminho do diretório onde os PDFs estão armazenados

for index, row in dados.iterrows():
    
    email_receiver = row['email']
    
    outlook = win32.Dispatch("Outlook.Application")
    message = outlook.CreateItem(0)
    message.To = email_receiver

    numero_recibo = index
    pdf_file = (f'recibo_atualizado{index}.pdf')

    pdf_path = os.path.join(caminho_recibo, pdf_file)

    if os.path.exists(pdf_path):
        message.Subject = "Recibo de Pagamento de Gorjetas - Empresa"
        message.Body = "Olá Parceiro, tudo bem?\nSegue o Recibo Referente às Gorjetas"
        attachment = message.Attachments.Add(pdf_path)
        message.Send()
    else:
        print(f'Arquivo PDF Não encontrado para {email_receiver}: {pdf_file}')

   
