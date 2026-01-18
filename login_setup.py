import os
import time
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager


def configurar_login():
    print("Iniciando navegador para configuração de Login...")
    print(
        "OBS: Certifique-se de que NÃO há nenhum Chrome aberto rodando este perfil específico."
    )

    options = Options()
    # CAMINHO EXATO que está no seu scraper.py
    # Isso garante que estamos salvando os cookies no mesmo lugar
    options.add_argument(
        "--user-data-dir=" + os.path.join(os.getcwd(), "chrome_profile")
    )
    options.add_argument("--profile-directory=ScraperProfile")

    # Remove flags que podem atrapalhar o login manual ou detecção de bot
    options.add_argument("--start-maximized")
    options.add_argument("--disable-infobars")

    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)

        print("\n--- NAVEGADOR ABERTO ---")
        print("1. Acesse: https://app.estuda.com/entrar")
        print("2. Faça seu login MANUALMENTE.")
        print("3. Marque a opção 'Manter-me conectado' se houver.")
        print("4. Navegue até uma questão qualquer para garantir que carregou.")
        print("5. VOLTE AQUI e aperte ENTER para fechar e salvar.")

        driver.get("https://app.estuda.com/entrar")

        input("\nPressione ENTER aqui no terminal depois de logar e testar...")

        driver.quit()
        print("Perfil salvo com sucesso! Agora pode rodar o scraper.py")

    except Exception as e:
        print(f"Erro: {e}")


if __name__ == "__main__":
    configurar_login()
