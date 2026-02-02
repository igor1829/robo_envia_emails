from playwright.sync_api import sync_playwright
import pandas as pd
import pyautogui as pag
import time
import pyperclip


CAMINHO_STATE = r"C:\Users\igor.amor\OneDrive - J&T EXPRESS - FILIAL SP\Envio_Fechamento_Drop\feishu_auth.json"

with sync_playwright() as p:
    print("🚀 Iniciando navegador...")
    browser = p.chromium.launch(headless=False)

    print("🔐 Carregando sessão autenticada...")
    context = browser.new_context(storage_state=CAMINHO_STATE)

    page = context.new_page()
    print("🌐 Abrindo Feishu...")
    page.goto("https://jtexpress.feishu.cn/next/messenger")
    

    def enviar_email():
        print("📧 Acessando área de e-mail...")
        time.sleep(15)
        pag.moveTo(pag.locateOnScreen('email.png', confidence=0.7)); pag.click()
        time.sleep(20)

        print("📊 Lendo planilha de emails...")
        df = pd.read_excel(r'C:\Users\igor.amor\OneDrive - J&T EXPRESS - FILIAL SP\Envio_Fechamento_Drop\email_drop.xlsx')
        df = df.dropna(subset=["E-mail de Envio", "Nome do DropOff", "CNPJ", "Quantidade Coletada", "Valor"])

        print(f"📨 Total de emails para envio: {len(df)}")

        for index, linha in df.iterrows():
            print(f"\n➡️ Iniciando envio {index + 1}...")

            email = str(linha["E-mail de Envio"])
            arq = str(linha["Nome do DropOff"])
            cnpj = str(linha["CNPJ"])
            qtd_col = str(linha["Quantidade Coletada"])
            valor = str(linha["Valor"])

            print(f"👤 Destinatário: {email}")
            print(f"📎 Arquivo: Coletados_{arq}.xlsx")

            print("✍️ Clicando em novo email...")
            pag.moveTo(pag.locateOnScreen('compose.png')); pag.click()
            time.sleep(7)

            print("📍 Preenchendo destinatário...")
            pag.moveTo(pag.locateCenterOnScreen('to.png', confidence=0.8)); pag.click()
            time.sleep(0.5)

            pag.write(email, interval=0.05); pag.press('tab'); pag.press('tab')

            print("📩 Preenchendo cópia...")
            time.sleep(0.5)
            pag.write("igor.cavalcante@jtexpress.com.br"); pag.press('tab'); pag.press('tab')

            print("📝 Preenchendo assunto...")
            time.sleep(0.5)
            pag.write(f"FECHAMENTO ATENÇAO AO PRAZO DE ENVIO FECHAMENTO JANEIRO DROP OFF - 02ª QUINZENA DE JANEIRO YoYi! {arq}"); pag.press('tab')

            print("📄 Preenchendo corpo do email...")
            time.sleep(0.5)
            texto_email = f"""Obs.: Esse e-mail é automático, dúvidas ou solicitações enviar para dropoff.sp@jtexpress.com.br ou 11 91689-3926.

Prezado(a), boa tarde!

Estamos entrando em contato para informar os valores referentes aos pagamentos realizados neste período, a fim de viabilizar a emissão da(s) respectiva(s) Nota(s) Fiscal(is).

Solicitamos a gentileza de ler atentamente todas as informações, pois a Nota Fiscal deve ser gerada exatamente conforme os dados informados abaixo.

Referente ao envio da NF, serão validadas apenas as que forem enviadas pelo LINK ou QRCODE que estarão NESTE e-mail.

✔ CNPJ DROPOFF: {cnpj}
✔ NOME DROPOFF: YoYi! {arq}
✔ QUANTIDADE COLETADA: {qtd_col}
✔ EXTRAVIO APLICADO: R$ -
✔ VALOR FATURADO: (Valor da NF) R$ {valor}
✔ EMPRESA PAGADORA: J&T EXPRESS
✔ CNPJ TOMADOR: 42.584.754/0352-14

Período de referência: 02ª QUINZENA DE JANEIRO (15-31)

Data prevista para pagamento: até 15 dias após a validação da NF.

Para envio da NF, por gentileza preencher o formulário com as informações necessárias e anexar o arquivo:

https://jtexpress.sg.feishu.cn/share/base/form/shrlgIc7JVrQIqdMcULvh7pYhue

O LINK ESTARÁ ATIVO PARA ENVIO DA NOTA FISCAL SOMENTE ATÉ DIA 22/01.  
NFs que não forem enviadas nesse período só poderão ser anexadas dia 01/02.

Em relação à etapa de validação, conforme previsto no Anexo I – Procedimento Operacional do contrato, informamos que a responsabilidade pelos extravios é atribuída ao ponto de Dropoff caso não seja identificado no sistema o recebimento dos pacotes em nossas bases.

Permanecemos à disposição para quaisquer dúvidas ou ajustes nas informações.

Assuntos relacionados ao Dropoff devem ser tratados exclusivamente nos canais oficiais:

⚠ Time Dropoff: 11 91704-4915 / Vanessa & Taynara G.  
⚠ Time Financeiro: 11 91689-3926 / Responsável Laís  
⚠ E-mail: dropoff.sp@jtexpress.com.br  

Atenciosamente,  
Time Dropoff
"""
            pyperclip.copy(texto_email)
            pag.hotkey("ctrl", "v")
            time.sleep(2)
            try:
                print("⚠️ Verificando permissão da área de transferência...")
                pag.moveTo(pag.locateCenterOnScreen('permitir.png', confidence=0.8)); pag.click()
                print("📎 Clicando em anexo...")
                time.sleep(1)
                pag.moveTo(pag.locateCenterOnScreen('anexo.png', confidence=0.8)); pag.click()

                print("📂 Selecionando caminho do arquivo...")
                time.sleep(2)
                pag.moveTo(pag.locateCenterOnScreen('caminho.png', confidence=0.8)); pag.click()

                print("⬆️ Anexando arquivo...")
                pag.write(rf"C:\Users\igor.amor\OneDrive - J&T EXPRESS - FILIAL SP\Envio_Fechamento_Drop\divisao_coletados\Coletados_{arq}.xlsx.xlsx"); pag.press('enter')

                time.sleep(3)
            except:

                print("📎 Clicando em anexo...")
                time.sleep(1)
                pag.moveTo(pag.locateCenterOnScreen('anexo.png', confidence=0.8)); pag.click()

                print("📂 Selecionando caminho do arquivo...")
                time.sleep(2)
                pag.moveTo(pag.locateCenterOnScreen('caminho.png', confidence=0.8)); pag.click()

                print("⬆️ Anexando arquivo...")
                pag.write(rf"C:\Users\igor.amor\OneDrive - J&T EXPRESS - FILIAL SP\Envio_Fechamento_Drop\divisao_coletados\Coletados_{arq}.xlsx.xlsx"); pag.press('enter')

                time.sleep(3)

            try: 
                print("⚠️ Verificando alerta de erro...")
                pag.locateCenterOnScreen('alerta.png', confidence=0.8); pag.press('enter')

                print("❌ Cancelando envio...")
                pag.moveTo(pag.locateCenterOnScreen('cancelar.png', confidence=0.8)); pag.click()

                time.sleep(1.5)

                print("🚪 Fechando janela de email...")
                pag.moveTo(pag.locateCenterOnScreen('fechar.png', confidence=0.8)); pag.click()

                print("🔁 Pulando para próximo email...")
                time.sleep(4)
                continue

            except:
                print("✅ Nenhum erro encontrado!")

                print("📤 Enviando email...")
                time.sleep(6)
                pag.moveTo(pag.locateCenterOnScreen('send.png', confidence=0.8)); pag.click()

                print("⏳ Aguardando envio concluir...")
                time.sleep(12)

                print("🎉 Email enviado com sucesso!")

        print("\n🏁 Processo finalizado!")


    enviar_email()

    # input("Logado automaticamente. ENTER para fechar.")

    browser.close()