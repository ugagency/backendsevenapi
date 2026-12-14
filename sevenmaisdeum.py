import ttkbootstrap as tb
from ttkbootstrap.constants import *
import subprocess
import threading
import os
from PIL import Image, ImageTk  # Para manipular imagem
from tkinter import BOTH
import sys

def executar_funcao():
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from coupa_descricao import coletar_descricoes
    from coupa_proposta import detectar_propostas, rotulo_proposta
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from openpyxl import Workbook, load_workbook
    from datetime import date, timedelta, datetime
    from tkinter.filedialog import asksaveasfilename
    import time
    import os
    import re
    import sys
    import json
    import tkinter as tk
    from tkinter import simpledialog

    # --- CONFIGURAÇÃO ---
    EXCEL_PATH = asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
        title="Salvar planilha como"
    )
    # Credenciais nunca ficam no código: vêm do .env (VALE_USER / VALE_PASS)
    # ou são pedidas na hora, se não houver .env na máquina.
    try:
        from dotenv import load_dotenv
        load_dotenv()
    except Exception:
        pass
    USER = os.getenv("VALE_USER")
    PASS = os.getenv("VALE_PASS")

    root = tk.Tk()
    root.withdraw()
    if not USER:
        USER = simpledialog.askstring(title="Coupa", prompt="Usuario do portal Coupa (Vale):")
    if not PASS:
        PASS = simpledialog.askstring(title="Coupa", prompt="Senha do portal Coupa (Vale):", show="*")
    if not USER or not PASS:
        print("Credenciais do Coupa nao informadas. Encerrando.")
        return
    data_usuario = simpledialog.askstring(
        title="Input",
        prompt="Digite a data desejada no formato DDMMAA (ex: 190825 para 19/08/25):"
    )
    if not (data_usuario and len(data_usuario.strip()) == 6 and data_usuario.isdigit()):
        raise ValueError("Data inválida! Use o formato DDMMAA, ex: 190825")

    # transforma input DDMMAA em string legível e em objeto date para comparações corretas
    HOJE_str = f"{data_usuario[:2]}/{data_usuario[2:4]}/{data_usuario[4:]}"
    
    def parse_date_str(s: str):
        """Tenta vários formatos e retorna datetime.date ou None."""
        for fmt in ("%d/%m/%y", "%d/%m/%Y"):
            try:
                return datetime.strptime(s.strip(), fmt).date()
            except Exception:
                continue
        return None

    HOJE = parse_date_str(HOJE_str)
    if not HOJE:
        raise ValueError("Data inválida após parse. Use DDMMAA ou DDMMAAAA.")
    root.destroy()

    ESTADOS = [
        'AC', 'AL', 'AP', 'AM', 'BA', 'CE', 'DF', 'ES', 'GO', 'MA', 'MT', 'MS', 'MG',
        'PA', 'PB', 'PR', 'PE', 'PI', 'RJ', 'RN', 'RS', 'RO', 'RR', 'SC', 'SP', 'SE', 'TO'
    ]

    MARCA_NAO_ENCONTRADA = "Marca nao encontrada"
    MARCA_FALHA = "Marca nao encontrada (falha na IA)"


    def _alertar_falha_marca(motivo: str, total_itens: int):
        """Avisa a equipe quando a extracao de marca falhou por inteiro. Nunca propaga excecao."""
        texto = (f"ALERTA: extracao de marca falhou em todos os lotes ({total_itens} itens). "
                 f"As linhas sairam como '{MARCA_FALHA}'. Motivo: {motivo}")
        print(texto)
        destino = os.getenv("ALERTA_EMAIL_PARA")
        host, usuario, senha = os.getenv("SMTP_HOST"), os.getenv("SMTP_USER"), os.getenv("SMTP_PASS")
        if not (destino and host and usuario and senha):
            print("AVISO: alerta por e-mail nao enviado (ALERTA_EMAIL_PARA/SMTP_* nao configurados).")
            return
        try:
            import smtplib
            from email.message import EmailMessage
            msg = EmailMessage()
            msg["Subject"] = "[Seven] Robo: extracao de marca falhou"
            msg["From"] = usuario
            msg["To"] = destino
            msg.set_content(texto)
            with smtplib.SMTP(host, int(os.getenv("SMTP_PORT", "587")), timeout=20) as s:
                s.starttls()
                s.login(usuario, senha)
                s.send_message(msg)
            print(f"Alerta de falha de marca enviado para {destino}.")
        except Exception as e:
            print(f"AVISO: falha ao enviar alerta por e-mail: {e}")


    def obter_marcas_em_lote(descricoes: list, tamanho_lote: int = 60) -> list:
        """Extrai a marca do produto a partir da DESCRICAO via OpenRouter, em lote.
        Retorna lista do mesmo tamanho/ordem de `descricoes`. Nunca propaga excecao.
        Lote que falha sai como MARCA_FALHA (diferente de MARCA_NAO_ENCONTRADA, que e resposta da IA).
        Se todos os lotes falharem, dispara _alertar_falha_marca."""
        import urllib.request
        import urllib.error

        total = len(descricoes)
        resultado = [MARCA_FALHA] * total
        if total == 0:
            return resultado

        chave = os.getenv("MARCA_OPENROUTER_KEY") or os.getenv("OS_OPENROUTER_KEY")
        if not chave:
            _alertar_falha_marca("MARCA_OPENROUTER_KEY nao configurada", total)
            return resultado

        modelo = os.getenv("MARCA_MODELO", "google/gemini-3.6-flash")
        lotes_ok = 0
        ultimo_erro = ""

        for inicio in range(0, total, tamanho_lote):
            fim = min(inicio + tamanho_lote, total)
            lote = descricoes[inicio:fim]

            itens = "\n".join(f"{i}: {(desc or '').strip()}" for i, desc in enumerate(lote))
            prompt = (
                "Voce e um extrator de marcas de produtos industriais. Para cada item numerado "
                "abaixo, identifique a MARCA do produto (fabricante), seguindo estas regras:\n"
                "- So extraia a marca se ela estiver EXPLICITAMENTE escrita no texto. NUNCA "
                "invente ou deduza uma marca a partir do tipo de produto.\n"
                "- NUNCA retorne \"VALE\" como marca — e o nome do cliente comprador, nao do "
                "fabricante.\n"
                f"- Se nao houver marca identificavel, retorne exatamente \"{MARCA_NAO_ENCONTRADA}\".\n"
                "- Retorne a marca em maiusculas, sem codigo de peca junto.\n"
                "- Responda APENAS com um objeto JSON puro, sem markdown, no formato: "
                '{"marcas": [{"indice": N, "marca": "..."}]}\n\n'
                f"Itens:\n{itens}"
            )
            corpo = json.dumps({
                "model": modelo,
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0,
                "response_format": {"type": "json_object"},
                "reasoning": {"effort": "low"},  # extracao simples: raciocinio curto, menos custo e latencia
            }).encode("utf-8")
            req = urllib.request.Request(
                "https://openrouter.ai/api/v1/chat/completions",
                data=corpo,
                headers={"Authorization": f"Bearer {chave}", "Content-Type": "application/json",
                         "X-Title": "Seven Robo Marca"},
                method="POST",
            )

            try:
                with urllib.request.urlopen(req, timeout=90) as resp:
                    conteudo = json.loads(resp.read().decode("utf-8"))["choices"][0]["message"]["content"] or ""
                conteudo = re.sub(r"```(?:json)?", "", conteudo).strip()
                dados = json.loads(conteudo)
                if isinstance(dados, dict):
                    dados = dados.get("marcas", [])
                if not isinstance(dados, list):
                    raise ValueError("resposta sem lista de marcas")

                # Lote respondido: o que a IA nao devolveu vira "nao encontrada" (resposta valida), nao falha
                for k in range(inicio, fim):
                    resultado[k] = MARCA_NAO_ENCONTRADA
                preenchidos = 0
                for item in dados:
                    if not isinstance(item, dict):
                        continue
                    idx = item.get("indice")
                    marca = item.get("marca")
                    if isinstance(idx, int) and 0 <= idx < len(lote) and marca:
                        resultado[inicio + idx] = str(marca).strip().upper()
                        preenchidos += 1
                lotes_ok += 1
                print(f"Marcas: lote {inicio}-{fim - 1}: {preenchidos}/{len(lote)} preenchidas.")
            except urllib.error.HTTPError as e:
                try:
                    detalhe = e.read().decode("utf-8", "replace")[:300]
                except Exception:
                    detalhe = ""
                ultimo_erro = f"HTTP {e.code} {detalhe}"
                print(f"AVISO: falha ao obter marcas do lote {inicio}-{fim - 1}: {ultimo_erro}")
            except Exception as e:
                ultimo_erro = f"{type(e).__name__}: {e}"
                print(f"AVISO: falha ao obter marcas do lote {inicio}-{fim - 1}: {ultimo_erro}")

        if lotes_ok == 0:
            _alertar_falha_marca(ultimo_erro or "erro desconhecido", total)
        return resultado

    # --- PREPARA PLANILHA ---
    if os.path.exists(EXCEL_PATH):
        os.remove(EXCEL_PATH)
    wb = Workbook()
    ws = wb.active
    ws.title = "Eventos"
    ws.append(["Numero do evento", "Titulo", "UF(VALE)", "DATA", "DESCRIÇÃO", "QTDE", "UNID. MED", "pagina de descrição", "Marca", "Proposta obrigatoria"])
    wb.save(EXCEL_PATH)

    # --- INICIA SELENIUM ---
    driver = webdriver.Chrome()
    wait = WebDriverWait(driver, 10)
    driver.get("https://vale.coupahost.com/sessions/supplier_login")

    # login
    wait.until(EC.presence_of_element_located((By.ID, "user_login")))
    driver.find_element(By.ID, "user_login").send_keys(USER)
    driver.find_element(By.ID, "user_password").send_keys(PASS, Keys.RETURN)

    # Clica no elemento de data duas vezes
    try:
        time_filter = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="ch_start_time"]')))
        time_filter.click()
        time.sleep(5)
        time_filter = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="ch_start_time"]')))
        time_filter.click()
    except:
        pass

    # Robo irá buscar todos os casos que a data inicio = data atual, até a ENCONTRAR ONTEM
    encontrou_ontem = False
    while True:
        time.sleep(5)
        tbody = wait.until(EC.presence_of_element_located((By.XPATH, '//*[@id="quote_request_table_tag"]')))
        print("tabela encontrada")
        linhas = tbody.find_elements(By.TAG_NAME, "tr")
        print(f"✅ Encontradas {len(linhas)} linhas na tabela.")

        # --- Buscar os números do evento ---
        for linha in linhas:
            try:
                colunas = linha.find_elements(By.TAG_NAME, "td")
                if not colunas or len(colunas) < 7:
                    continue

                # pula a linha se existir o ícone amarelo (flag_yellow) em qualquer lugar da linha
                yellow_flags = linha.find_elements(By.CSS_SELECTOR, "img[src*='flag_yellow']")
                if yellow_flags:
                    print("Pulando linha porque contém flag_yellow")
                    continue

                # Identifica Status (Coluna 4 - 0-based)
                try:
                    status_text = colunas[4].text.strip()
                    if "Concluído" in status_text:
                        print(f"⚠️ Status '{status_text}'. Pulando linha.")
                        continue
                except Exception as e:
                    print(f"Erro ao verificar status: {e}")

                data_inicio_str = colunas[2].text.strip()
                data_inicio = parse_date_str(data_inicio_str)
                if data_inicio is None:
                    print(f"⚠️ Não foi possível interpretar a data '{data_inicio_str}'. Pulando linha.")
                    continue

                if data_inicio < HOJE:
                    encontrou_ontem = True
                    print(f"❌ Encontrou data anterior a HOJE ({HOJE.strftime('%d/%m/%Y')}): {data_inicio.strftime('%d/%m/%Y')}. Parando a coleta.")
                    break

                if data_inicio != HOJE:
                    print(f"⚠️ Data {data_inicio.strftime('%d/%m/%Y')} não é igual a HOJE ({HOJE.strftime('%d/%m/%Y')}). Ignorando linha.")
                    continue
                numero_evento = colunas[0].find_element(By.TAG_NAME, "a").text.strip()
                data_final = colunas[3].text.strip()
                print(f"Número do evento: {numero_evento} | Data final: {data_final}")

                ws.append([numero_evento, '', '', data_final, '', '', '', '', '', ''])

            except Exception as e:
                print(f"⚠️ Não foi possível extrair dados da linha: {e}")

        if encontrou_ontem:
            break

        try:
            proximo = driver.find_element(By.CLASS_NAME, "next_page")
            print("✅ Botão 'Avançar' encontrado, clicando...")
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", proximo)
            time.sleep(1)
            proximo.click()
            print("✅ Botão 'Avançar' clicado.")
            time.sleep(3)
        except Exception as e:
            print(f"Não tem mais páginas ou erro ao clicar no botão 'Avançar': {e}")
            break

    wb.save(EXCEL_PATH)
    print(f"💾 Planilha salva em: {EXCEL_PATH}")

    # --- DETALHA CADA EVENTO ---
    wb = load_workbook(EXCEL_PATH)
    ws = wb["Eventos"]

    for row in ws.iter_rows(min_row=2):
        evento = row[0].value
        if not evento:
            continue
            
        print(f"[{datetime.now().strftime('%d/%m/%Y %H:%M:%S')}] Detalhando evento: {evento}")
        
        driver.get(f"https://vale.coupahost.com/quotes/external_responses/{evento}/edit")
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))

        # --- VERIFICA EXISTÊNCIA DA PÁGINA DE DESCRIÇÃO ---
        try:
            botoes1 = driver.find_elements(By.XPATH, '//*[@id="pageContentWrapper"]/div[3]/div[2]/a[2]/span')
            if not botoes1:
                driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                botoes2 = driver.find_elements(By.ID, 'quote_response_submit')
                if botoes2:
                    botoes2[0].click()
        except Exception:
            row[7].value = "Erro ao verificar página de descrição"

        # Scroll e abre seção das informações
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        # Tenta encontrar o seletor principal ou o fallback conforme solicitado
        try:
            wait.until(EC.presence_of_element_located((By.CLASS_NAME, "s-expandLines")))
            seletor_atual = (By.CLASS_NAME, "s-expandLines")
            query_css = ".s-expandLines"
        except:
            print("⚠️ s-expandLines não encontrado, tentando fallback...")
            fallback_css = ".sidebar.-supplier.-borderLeft.flexPosition__element.-shrink.s-expandSidebar.-clickable"
            try:
                wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, fallback_css)))
                seletor_atual = (By.CSS_SELECTOR, fallback_css)
                query_css = fallback_css
            except:
                print(f"⚠️ Nenhum seletor de expansão encontrado no evento {evento}")
                continue

        elementos = driver.find_elements(*seletor_atual)

        if not elementos:
            print(f"⚠️ Nenhum elemento de expansão encontrado no evento {evento}")
            continue

        # --- PROPOSTA OBRIGATORIA (asterisco em 'Resposta a Proposta Tecnica/Comercial') ---
        # Lido do HTML da pagina ja aberta; vale para todas as linhas (itens) do evento.
        try:
            _det_prop = detectar_propostas(driver.page_source)
            proposta_evento = rotulo_proposta(_det_prop)
        except Exception as e_prop:
            _det_prop, proposta_evento = {"trechos": []}, "Nao verificado"
            print(f"  AVISO: falha ao ler proposta obrigatoria do evento {evento}: {type(e_prop).__name__}")
        print(f"  Proposta obrigatoria: {proposta_evento}")
        if proposta_evento != "Nenhuma":
            print(f"  Proposta: trechos lidos {_det_prop.get('trechos')}")
        if ws.cell(row=1, column=10).value in (None, ""):
            ws.cell(row=1, column=10, value="Proposta obrigatoria")

        # Duplicar a linha do evento pelo número de elementos encontrados
        linhas_evento = [row]
        if len(elementos) > 1:
            for i in range(len(elementos) - 1):
                nova_linha = [evento, row[1].value, row[2].value, row[3].value, '', '', '', '', '', '']
                ws.append(nova_linha)
            wb.save(EXCEL_PATH)
            linhas_evento = [r for r in ws.iter_rows(min_row=2) if r[0].value == evento]

        # Percorre cada s-expandLines e coleta os dados (re-fetch a cada iteração, marca processed via JS)
        def click_element_retry(el, attempts=4, pause=0.4):
            from selenium.common.exceptions import (
                StaleElementReferenceException,
                ElementClickInterceptedException,
                ElementNotInteractableException,
                WebDriverException,
            )
            for _ in range(attempts):
                try:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                    time.sleep(0.15)
                    el.click()
                    return True
                except (StaleElementReferenceException, ElementClickInterceptedException, ElementNotInteractableException, WebDriverException):
                    try:
                        driver.execute_script("arguments[0].click();", el)
                        return True
                    except Exception:
                        time.sleep(pause)
            return False

        # determina quantos existem no DOM no momento (evita usar lista obsoleta)
        # determina quantos existem no DOM no momento (evita usar lista obsoleta)
        total = driver.execute_script(f"return document.querySelectorAll('{query_css}').length")
        if total == 0:
            print(f"⚠️ Nenhum elemento de expansão encontrado no evento {evento}")
            continue

        # duplicar linha já feito acima; garante linhas_evento atualizado
        linhas_evento = [r for r in ws.iter_rows(min_row=2) if r[0].value == evento]
        for _r in linhas_evento:
            ws.cell(row=_r[0].row, column=10, value=proposta_evento)

        processed = 0
        max_attempts_per_index = 5
        idx = 0
        while processed < total and idx < total:
            # re-obtem a lista sempre
            try:
                elementos = driver.find_elements(*seletor_atual)
            except Exception:
                time.sleep(0.3)
                elementos = driver.find_elements(*seletor_atual)

            if idx >= len(elementos):
                # DOM encolheu — tenta refetch algumas vezes
                retry_try = 0
                while retry_try < 3 and idx >= len(elementos):
                    time.sleep(0.4)
                    elementos = driver.find_elements(By.CLASS_NAME, "s-expandLines")
                    retry_try += 1
                if idx >= len(elementos):
                    print(f"⚠️ Índice {idx} fora do range atual ({len(elementos)}). Pulando.")
                    idx += 1
                    continue

            el = elementos[idx]

            # evita re-processar elemento já marcado
            already = driver.execute_script("return arguments[0].getAttribute('data-processed')", el)
            if already:
                idx += 1
                processed += 1
                continue

            # tenta clicar de forma robusta
            if not click_element_retry(el, attempts=4, pause=0.4):
                print(f"⚠️ Falha ao clicar no expandLines index {idx} do evento {evento}")
                # marca como processado para não travar loop
                try:
                    driver.execute_script("arguments[0].setAttribute('data-processed','1')", el)
                except Exception:
                    pass
                idx += 1
                processed += 1
                continue

            # após clique, espera conteúdo de detalhe carregar (linha expandida)
            try:
                wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, ".s-itemsAndServicesLine.-expanded")))
                time.sleep(0.25)
            except Exception:
                time.sleep(0.4)

            # atualiza linhas_evento porque podem ter sido adicionadas
            linhas_evento = [r for r in ws.iter_rows(min_row=2) if r[0].value == evento]
            try:
                linha_atual = linhas_evento[idx]
            except Exception:
                # se não existir, tenta mapear para próxima disponível
                if linhas_evento:
                    linha_atual = linhas_evento[-1]
                else:
                    print(f"⚠️ Não há linha disponível para evento {evento} no idx {idx}")
                    # marca e segue
                    try:
                        driver.execute_script("arguments[0].setAttribute('data-processed','1')", el)
                    except Exception:
                        pass
                    idx += 1
                    processed += 1
                    continue

            # coleta campos — seletores por classe CSS, compatíveis com ambos layouts
            print(f"  Item {idx + 1}/{total}: coletando campos...")

            # Escopo: a linha atualmente expandida
            try:
                wait.until(EC.presence_of_element_located(
                    (By.CSS_SELECTOR, ".s-itemsAndServicesLine.-expanded")
                ))
                linha_dom = driver.find_element(By.CSS_SELECTOR, ".s-itemsAndServicesLine.-expanded")
            except Exception:
                time.sleep(1)
                try:
                    linha_dom = driver.find_element(By.CSS_SELECTOR, ".s-itemsAndServicesLine.-expanded")
                except Exception:
                    linha_dom = driver

            def buscar_texto(seletores, escopo=None):
                """Tenta uma lista de seletores CSS e retorna o primeiro texto não vazio."""
                alvo = escopo if escopo is not None else linha_dom
                for sel in seletores:
                    try:
                        el = alvo.find_element(By.CSS_SELECTOR, sel)
                        txt = (el.text or "").strip()
                        if txt:
                            return txt
                    except Exception:
                        continue
                return ""

            # --- QUANTIDADE ---
            qtde = buscar_texto([".s-quantity .s-value"])
            linha_atual[5].value = qtde if qtde else 'N/A'

            # --- UNIDADE ---
            unid = buscar_texto([".s-quantity .s-unit"])
            linha_atual[6].value = unid if unid else 'N/A'

            # --- DESCRIÇÃO (concatena todos os campos preenchidos; ver coupa_descricao.py) ---
            descri, campos_usados = coletar_descricoes(linha_dom)
            if descri:
                linha_atual[4].value = descri
                print(f"  Item {idx + 1}/{total}: descricao de {campos_usados}")
            else:
                linha_atual[4].value = 'N/A'
                print(f"  AVISO: nenhum campo de descricao encontrado no evento {evento} item {idx+1}")

            # --- TÍTULO (aceita separador "||" ou "|") ---
            titulo_raw = buscar_texto([".s-description p.s-textField"])
            if titulo_raw:
                m_tit = re.match(r"^\s*(\d+)", titulo_raw)
                linha_atual[1].value = m_tit.group(1) if m_tit else titulo_raw.split("|")[0].strip()
            else:
                linha_atual[1].value = "Titulo nao encontrado"

            # --- UF (cascata: endereço de entrega -> varredura geral da linha) ---
            found = None
            endereco_txt = buscar_texto([
                ".s-ship_to_address .s-itemsAndServicesAddressLine",
                ".s-ship_to_address .addressLines",
            ])

            if endereco_txt:
                texto = endereco_txt.upper()
                # padrão "CEP CIDADE UF"
                m_uf = re.search(r'\d{5}-?\d{3}\s+.+?\s+([A-Z]{2})\s*(?:\n|$)', texto)
                if m_uf and m_uf.group(1) in ESTADOS:
                    found = m_uf.group(1)
                if not found:
                    m_uf = re.search(r'-\s*([A-Z]{2})\s*-\s*BR', texto)
                    if m_uf and m_uf.group(1) in ESTADOS:
                        found = m_uf.group(1)
                if not found:
                    for t in re.findall(r'\b[A-Z]{2}\b', texto):
                        if t in ESTADOS:
                            found = t
                            break

            # fallback: varre todo o texto da linha expandida
            if not found:
                try:
                    combined = (linha_dom.text or "").upper()
                    m_uf = re.search(r'-\s*([A-Z]{2})\s*-\s*BR', combined)
                    if m_uf and m_uf.group(1) in ESTADOS:
                        found = m_uf.group(1)
                    if not found:
                        for sig in ESTADOS:
                            if re.search(r'\b' + re.escape(sig) + r'\b', combined):
                                found = sig
                                break
                except Exception:
                    pass

            linha_atual[2].value = found if found else 'UF nao encontrada'
            if not found:
                print(f"  AVISO: UF nao encontrada no evento {evento} item {idx+1}")

            print(f"  Item {idx + 1}/{total}: titulo={linha_atual[1].value!r} | uf={linha_atual[2].value!r} | qtde={linha_atual[5].value!r} | unid={linha_atual[6].value!r}")

            # fecha o detalhe (tenta vários métodos)
            try:
                time.sleep(0.2)
                fechar = None
                try:
                    fechar = driver.find_element(By.CSS_SELECTOR, "button.button.s-cancel")
                except Exception:
                    try:
                        fechar = driver.find_element(By.XPATH, "//button[contains(concat(' ', normalize-space(@class), ' '), ' s-cancel ') and contains(., 'Cancelar')]")
                    except Exception:
                        fechar = None
                if fechar:
                    click_element_retry(fechar, attempts=3, pause=0.2)
                    time.sleep(0.25)
            except Exception:
                pass

            # marca como processado (para não reprocessar se DOM reorganizar)
            try:
                driver.execute_script("arguments[0].setAttribute('data-processed','1')", el)
            except Exception:
                pass

            processed += 1
            idx += 1

        wb.save(EXCEL_PATH)
    # Ordena a planilha por "Numero do evento" (coluna A) para agrupar linhas com o mesmo número
    try:
        wb = load_workbook(EXCEL_PATH)
        ws = wb["Eventos"]
        rows = list(ws.iter_rows(min_row=2, values_only=True))

        descricoes = [r[4] if len(r) > 4 else '' for r in rows]
        print(f"--- Extraindo marcas via OpenRouter para {len(descricoes)} item(ns) ---")
        marcas = obter_marcas_em_lote(descricoes)
        rows = [r[:8] + (marcas[i],) + ((r[9] if len(r) > 9 else None),) for i, r in enumerate(rows)]

        def sort_key(row):
            v = row[0]
            if v is None:
                return (1, "")
            s = str(v).strip()
            try:
                return (0, int(s))      # números antes de strings, ordenados numericamente
            except Exception:
                return (1, s.lower())   # strings ordenadas alfabeticamente

        rows_sorted = sorted(rows, key=sort_key)

        # remove linhas antigas (todas a partir da linha 2) e escreve ordenado
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        for r in rows_sorted:
            ws.append(list(r))

        wb.save(EXCEL_PATH)
    except Exception as e:
        print(f"⚠️ Falha ao ordenar a planilha: {e}")

    try:
        driver.quit()
    except:
        pass


# --- INTERFACE ---
janela = tb.Window(themename="flatly")
janela.title("Robô de Eventos - Seven")
janela.geometry("800x400")
janela.resizable

frame = tb.Frame(janela, padding=20)
frame.pack(fill=BOTH, expand=True)

# Título
titulo = tb.Label(frame, text="Robô de Eventos Seven", font=("Segoe UI", 18, "bold"))
titulo.pack(pady=(0, 20))

# Botão de iniciar
botao_iniciar = tb.Button(frame, text="Iniciar Robô", bootstyle=SUCCESS, width=30, command=executar_funcao)
botao_iniciar.pack(pady=5)

# Status
status_var = tb.StringVar(value="Aguardando início...")
status_label = tb.Label(frame, textvariable=status_var, bootstyle=INFO)
status_label.pack(pady=(20, 0))

janela.mainloop()