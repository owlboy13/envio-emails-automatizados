import pandas as pd
import win32com.client as win32
import random
import time
from tqdm.auto import tqdm


def printbar():
    print('-' * 50)


def load_template(file_html: str):
    with open(file_html, 'r', encoding='utf-8') as file:
        return file.read()


def main():
    # Solicitar o nome da planilha
    name_planilha = input('Digite o nome da planilha aqui e aperte ENTER: ')
    format_xslx = '.xlsx'

    # Lendo arquivo Excel
    caminho_planilha = name_planilha + format_xslx
    try:
        planilha_excel = pd.read_excel(caminho_planilha)
    except FileNotFoundError:
        print("Planilha não encontrada. Verifique o nome e tente novamente.")
        return

    printbar()

    # Solicitar assunto e corpo do email
    assunto_email = "Assunto"
    corpo_email = load_template('teste.html')


    # ENVIO DE EMAILS
    print()
    autoriz_send = input('Posso enviar os e-mails? (sim/não) ').lower()
    printbar()

    if autoriz_send in ('sim', 's'):
        try:
            outlook = win32.Dispatch("Outlook.Application")
            for index, row in tqdm(planilha_excel.iterrows(), total=planilha_excel.shape[0]):
                try:
                    # Lendo email na planilha
                    email_receiver = row['email']

                    # Criando o e-mail no Outlook
                    message = outlook.CreateItem(0)
                    message.To = email_receiver
                    message.Subject = assunto_email
                    message.BodyFormat = 2
                    message.HTMLBody = corpo_email

                    message.Save()
                    message.Send()
                    print(f"E-mail enviado para {email_receiver}")

                except Exception as e:
                    print(f'Ocorreu um erro ao enviar o e-mail para {email_receiver}: {e}')

                # Intervalo para cada email enviado 
                time.sleep(random.uniform(30, 60))

                # Dividir o envio em lotes menores de 30
                if (index + 1) % 30 == 0:
                    printbar()
                    print('Tempo de espera de 10 a 15 minutos a cada 30 emails enviados...')
                    time.sleep(random.uniform(600, 900))  # Esperar entre 10 e 15 minutos
                    printbar()

        except Exception as e:
            print(f"Ocorreu um erro ao enviar os e-mails: {e}")
    else:
        print('Programa finalizado, nenhuma mensagem foi enviada.')

    printbar()
    input('Envio dos e-mails finalizado. Aperte enter para sair do programa...')


if __name__ == '__main__':
    main()
