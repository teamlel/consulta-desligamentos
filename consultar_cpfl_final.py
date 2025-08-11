from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from webdriver_manager.chrome import ChromeDriverManager
from datetime import datetime, timedelta
import time
import csv
import unicodedata
from pathlib import Path

# Configurações
CIDADES = ['Iperó', 'Sorocaba', 'Boituva', 'Capela do Alto']
DIAS_CONSULTA = 7  # Consulta por 7 dias
HOJE = datetime.now()
DATA_INICIO = HOJE.strftime('%d/%m/%Y')
DATA_FIM = (HOJE + timedelta(days=DIAS_CONSULTA)).strftime('%d/%m/%Y')
ARQUIVO_SAIDA = f"desligamentos_cpfl.csv"
URL = "https://spir.cpfl.com.br/Publico/ConsultaDesligamentoProgramado/Visualizar/4"

def configurar_navegador():
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-blink-features=AutomationControlled")
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": "Object.defineProperty(navigator, 'webdriver', { get: () => undefined })"
    })
    return driver

def esperar_elemento(driver, locator, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located(locator)
    )

def selecionar_consulta_localizacao(driver):
    try:
        card = esperar_elemento(driver, (By.ID, "card-tipo-consulta-localizacao"))
        card.click()
        time.sleep(1)
        return True
    except Exception as e:
        print(f"[ERRO] Tipo de consulta: {e}")
        return False

def preencher_periodo(driver, inicio, fim):
    try:
        driver.execute_script(f"document.getElementsByName('from')[0].value = '{inicio}'")
        driver.execute_script(f"document.getElementsByName('to')[0].value = '{fim}'")
        print(f"✅ Período preenchido via JS: {inicio} a {fim}")
        return True
    except Exception as e:
        print(f"[ERRO] Preencher período: {e}")
        return False

def normalizar_texto(txt):
    return unicodedata.normalize('NFKD', txt).encode('ASCII', 'ignore').decode().lower()

def selecionar_municipio(driver, cidade):
    try:
        # Garante arquivo debug
        debug_file = Path("cidades_encontradas.csv")
        if not debug_file.exists():
            with open(debug_file, "w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["Cidade Procurada", "Opções Encontradas"])

        # Espera e abre o dropdown
        dropdown = esperar_elemento(driver, (By.XPATH, "//span[@class='select2-selection__arrow']"))
        driver.execute_script("arguments[0].scrollIntoView(true);", dropdown)
        WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.XPATH, "//span[@class='select2-selection__arrow']")))
        dropdown.click()
        time.sleep(0.5)

        # Campo de pesquisa
        campo_pesquisa = esperar_elemento(driver, (By.XPATH, "//input[@class='select2-search__field']"))
        ActionChains(driver).move_to_element(campo_pesquisa).click().perform()
        campo_pesquisa.clear()
        campo_pesquisa.send_keys(cidade)

        # Aguarda opções
        WebDriverWait(driver, 5).until(
            EC.presence_of_all_elements_located((By.XPATH, "//li[contains(@class, 'select2-results__option')]"))
        )
        time.sleep(0.5)

        # Lista e salva
        opcoes = driver.find_elements(By.XPATH, "//li[contains(@class, 'select2-results__option')]")
        nomes_opcoes = [o.text.strip() for o in opcoes]
        print(f"[DEBUG] Opções encontradas para '{cidade}': {nomes_opcoes}")
        with open(debug_file, "a", encoding="utf-8", newline="") as f:
            writer = csv.writer(f)
            writer.writerow([cidade, ", ".join(nomes_opcoes)])

        # Seleciona
        for opcao in opcoes:
            texto = opcao.text.strip()
            if normalizar_texto(cidade) in normalizar_texto(texto):
                opcao.click()
                print(f"✅ Cidade selecionada: {texto}")
                return True

        raise Exception("Cidade não encontrada na lista.")

    except Exception as e:
        print(f"[ERRO] Município '{cidade}': {e}")
        return False

def extrair_dados_desligamento(driver):
    try:
        time.sleep(3)
        try:
            no_content = driver.find_element(By.ID, "main-content__consulta__listagem__no-content")
            if no_content.is_displayed():
                return []
        except:
            pass
        
        desligamentos = []
        municipio_element = esperar_elemento(driver, (By.CSS_SELECTOR, ".consulta__listagem__resultados__municipio__titulo"))
        municipio = municipio_element.text.replace("Município:", "").strip()
        
        itens_timeline = driver.find_elements(By.CSS_SELECTOR, ".consulta__listagem__resultados__timeline__item")
        
        for item in itens_timeline:
            try:
                data = item.find_element(By.CSS_SELECTOR, ".consulta__listagem__resultados__timeline__item__date").text.strip()
                content_id = item.get_attribute("data-for").replace("#", "")
                conteudo = driver.find_element(By.ID, content_id)
                horario = conteudo.find_element(By.CSS_SELECTOR, ".consulta__listagem__resultados__timeline__item__content__accordion__horario").text.strip()
                documento = conteudo.find_element(By.CSS_SELECTOR, ".consulta__listagem__resultados__timeline__item__content__accordion__documento").text.strip()
                
                bairros = []
                bairros_elements = conteudo.find_elements(By.CSS_SELECTOR, ".consulta__listagem__resultados__timeline__item__content__accordion__content__bairro")
                
                for bairro_element in bairros_elements:
                    try:
                        bairro = bairro_element.find_element(By.CSS_SELECTOR, ".consulta__listagem__resultados__timeline__item__content__accordion__content__bairro__descricao strong").text.strip()
                        rua = ""
                        try:
                            rua_element = bairro_element.find_element(By.XPATH, "./following-sibling::div[contains(@class, 'consulta__listagem__resultados__timeline__item__content__accordion__content__bairro__content')]//div[contains(@class, 'consulta__listagem__resultados__timeline__item__content__accordion__content__bairro__content__rua')]")
                            rua = rua_element.find_element(By.TAG_NAME, "strong").text.strip()
                        except:
                            pass
                        
                        bairros.append({
                            "nome": bairro,
                            "rua": rua
                        })
                    except:
                        continue
                
                desligamentos.append({
                    "municipio": municipio,
                    "data": data,
                    "horario": horario,
                    "documento": documento,
                    "bairros": bairros
                })
                
            except Exception as e:
                print(f"[ERRO] Ao extrair item da timeline: {e}")
                continue
        
        return desligamentos
        
    except Exception as e:
        print(f"[ERRO] Ao extrair dados: {e}")
        return []

def executar_consulta(driver):
    try:
        esperar_elemento(driver, (By.ID, "btn-pesquisar")).click()
        time.sleep(5)
        desligamentos = extrair_dados_desligamento(driver)
        
        if not desligamentos:
            return "Nenhum desligamento programado encontrado no período"
        
        resultados_formatados = []
        for desligamento in desligamentos:
            resultado = f"Data: {desligamento['data']}\nHorário: {desligamento['horario']}\nDocumento: {desligamento['documento']}"
            for bairro in desligamento['bairros']:
                resultado += f"\nBairro: {bairro['nome']}"
                if bairro['rua']:
                    resultado += f"\nRua: {bairro['rua']}"
            resultados_formatados.append(resultado)
        
        return "\n\n".join(resultados_formatados)
        
    except Exception as e:
        return f"[ERRO] Execução: {str(e)}"

def salvar_csv(linhas):
    with open(ARQUIVO_SAIDA, 'w', newline='', encoding='utf-8-sig') as arquivo:
        writer = csv.writer(arquivo, delimiter=';')
        writer.writerow(['Cidade', 'Período Consultado', 'Resultados'])
        for linha in linhas:
            cidade = linha[0]
            periodo = linha[2]
            resultado = linha[3]
            if resultado.startswith("Erro:") or resultado.startswith("Nenhum desligamento"):
                writer.writerow([
                    f"Cidade: {cidade}",
                    f"Período consultado: {periodo}",
                    resultado
                ])
            else:
                writer.writerow([
                    f"Cidade: {cidade}",
                    f"Período consultado: {periodo}",
                    resultado.replace('\n\n', '\n')
                ])

def main():
    resultados = []
    driver = configurar_navegador()
    try:
        driver.get(URL)
        time.sleep(3)
        for cidade in CIDADES:
            print(f"\n🔍 Consultando: {cidade}")
            if not selecionar_consulta_localizacao(driver):
                resultados.append([cidade, DATA_INICIO, f"{DATA_INICIO} a {DATA_FIM}", "Erro: Tipo de consulta"])
                continue
            if not preencher_periodo(driver, DATA_INICIO, DATA_FIM):
                resultados.append([cidade, DATA_INICIO, f"{DATA_INICIO} a {DATA_FIM}", "Erro: Período"])
                continue
            if not selecionar_municipio(driver, cidade):
                resultados.append([cidade, DATA_INICIO, f"{DATA_INICIO} a {DATA_FIM}", "Erro: Município"])
                continue
            resultado = executar_consulta(driver)
            resultados.append([cidade, DATA_INICIO, f"{DATA_INICIO} a {DATA_FIM}", resultado])
            print(f"📄 Resultado: {resultado[:200]}...")
            time.sleep(2)
            driver.get(URL)
            time.sleep(2)
    except Exception as e:
        print(f"\n[ERRO FATAL]: {e}")
    finally:
        driver.quit()
        salvar_csv(resultados)
        print(f"\n📁 Arquivo gerado: {ARQUIVO_SAIDA}")

if __name__ == "__main__":
    main()
