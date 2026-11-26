from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

wb = load_workbook("cadastrar_pecas.xlsx", data_only=True)
ws = wb.active

with sync_playwright() as p:
    browser = p.chromium.launch(channel="chrome", headless=False)

    page = browser.new_page()

    page.goto("")
    input("Faça login no Pipefy, espere a tabela carregar e pressione ENTER aqui no terminal...")

    for linha in ws.iter_rows(min_row=2, values_only=True):
        codigo, nome, codigo_nome = linha[:3]
        if not codigo:
            continue

        # 1. Clica no botão para abrir o formulário e aguarda 1s
        page.get_by_role("button", name="Adicionar peça").click()
        page.wait_for_timeout(1000)

        # 2. Localiza o modal e preenche os 3 campos
        modal = page.get_by_test_id("start-form-wrapper")
        campos = modal.get_by_test_id("textfield-input")

        campos.nth(0).fill(str(codigo))       # * CÓDIGO:
        campos.nth(1).fill(str(nome))         # * NOME:
        campos.nth(2).fill(str(codigo_nome))  # * CÓDIGO - NOME:

        # 3. Aguarda 1s para o Pipefy validar os campos antes de clicar em salvar
        page.wait_for_timeout(1000)

        # 4. Clica no botão interno para salvar e aguarda o modal fechar + 1s de respiro
        modal.get_by_role("button", name="Adicionar peça").click()
        modal.wait_for(state="hidden")
        page.wait_for_timeout(1000)

        print(f"Cadastrado: {codigo_nome}")

    print("Finalizado com sucesso!")
    browser.close()
