# -*- coding: utf-8 -*-
"""
Scraper de Questões - Estuda.com
Extrai questões do banco de questões e gera documento Word formatado.
"""

import os
import re
import time
import requests
from datetime import datetime
from io import BytesIO
from urllib.parse import urlparse, parse_qs, urlencode, urlunparse
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
from PIL import Image
import html

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException


class ScraperQuestoes:
    """Scraper principal usando Selenium"""

    def __init__(self):
        self.driver = None
        self.todas_questoes = []
        self.conteudo = ""
        self.topico = ""

    def iniciar(self):
        """Inicia o navegador Chrome"""
        print("Iniciando navegador...")

        options = Options()
        # Usa perfil temporário para evitar conflito com Chrome aberto
        options.add_argument("--user-data-dir=" + os.path.join(os.getcwd(), "chrome_profile"))
        options.add_argument("--profile-directory=ScraperProfile")
        options.add_argument("--start-maximized")
        options.add_argument("--disable-extensions")
        options.add_argument("--disable-popup-blocking")
        options.add_argument("--no-first-run")
        options.add_argument("--no-default-browser-check")
        options.add_argument("--disable-infobars")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--no-sandbox")

        try:
            # Tenta usar webdriver-manager primeiro
            from webdriver_manager.chrome import ChromeDriverManager
            service = Service(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=options)
        except Exception as e:
            print(f"webdriver-manager falhou: {e}")
            print("Tentando usar ChromeDriver do sistema...")
            try:
                self.driver = webdriver.Chrome(options=options)
            except Exception as e2:
                print(f"Erro ao iniciar Chrome: {e2}")
                print("\nTentando com Microsoft Edge...")
                try:
                    from selenium.webdriver.edge.options import Options as EdgeOptions
                    from selenium.webdriver.edge.service import Service as EdgeService
                    from webdriver_manager.microsoft import EdgeChromiumDriverManager

                    edge_options = EdgeOptions()
                    edge_options.add_argument("--start-maximized")
                    edge_service = EdgeService(EdgeChromiumDriverManager().install())
                    self.driver = webdriver.Edge(service=edge_service, options=edge_options)
                except Exception as e3:
                    print(f"Edge também falhou: {e3}")
                    print("\nFeche todas as janelas do Chrome e tente novamente.")
                    raise

        self.driver.implicitly_wait(10)
        print("Navegador iniciado!")

    def fechar(self):
        """Fecha o navegador"""
        if self.driver:
            self.driver.quit()
            self.driver = None

    def _construir_url_pagina(self, url_base, inicio_valor):
        """Constrói URL com valor específico de inicio"""
        parsed = urlparse(url_base)
        params = parse_qs(parsed.query)
        params['inicio'] = [str(inicio_valor)]
        new_query = urlencode(params, doseq=True)
        return urlunparse((parsed.scheme, parsed.netloc, parsed.path,
                          parsed.params, new_query, parsed.fragment))

    def _extrair_inicio_url(self, url):
        """Extrai valor de inicio da URL"""
        parsed = urlparse(url)
        params = parse_qs(parsed.query)
        inicio = params.get('inicio', [''])[0]
        try:
            return int(inicio) if inicio else 0
        except:
            return 0

    def _extrair_filtros(self, html_content):
        """
        Extrai Conteúdo e Tópico Específico dos filtros da página.
        Estrutura do site estuda.com:
        - subcat (id=subcat1) = Conteúdo
        - subcat2 (id=subcat2) = Tópico Específico
        - cat = Disciplina (ex: Matemática)
        """
        soup = BeautifulSoup(html_content, 'html.parser')
        parsed = urlparse(self.driver.current_url)
        params = parse_qs(parsed.query)

        conteudo = ""
        topico = ""
        disciplina = ""

        # === EXTRAI DISCIPLINA DO H1 ===
        h1 = soup.find('h1')
        if h1:
            # O h1 tem formato: "Questões de <a>Matemática</a>"
            link = h1.find('a')
            if link:
                disciplina = link.get_text(strip=True)

        # === EXTRAI CONTEÚDO (subcat) DA URL E SELECT ===
        subcat_values = params.get('subcat', params.get('subcat[]', []))
        if subcat_values:
            subcat_value = subcat_values[0] if isinstance(subcat_values, list) else subcat_values
            # Busca o texto da opção correspondente no select subcat1
            select_conteudo = soup.find('select', id='subcat1')
            if select_conteudo:
                option = select_conteudo.find('option', value=str(subcat_value))
                if option:
                    conteudo = option.get_text(strip=True)

        # === EXTRAI TÓPICO (subcat2) DA URL E SELECT ===
        subcat2_values = params.get('subcat2', params.get('subcat2[]', []))
        if subcat2_values:
            subcat2_value = subcat2_values[0] if isinstance(subcat2_values, list) else subcat2_values
            # Busca o texto da opção correspondente no select subcat2
            select_topico = soup.find('select', id='subcat2')
            if select_topico:
                option = select_topico.find('option', value=str(subcat2_value))
                if option:
                    topico = option.get_text(strip=True)

        # === FALLBACK: USA DISCIPLINA COMO CONTEÚDO SE NÃO HOUVER FILTRO ===
        if not conteudo and disciplina:
            conteudo = disciplina

        # === FALLBACK: EXTRAI DO TÍTULO DA PÁGINA ===
        if not conteudo:
            title = soup.find('title')
            if title:
                # Formato: "Questões de Matemática | Estuda.com"
                title_text = title.get_text(strip=True)
                match = re.search(r'Questões\s+de\s+(.+?)\s*\|', title_text)
                if match:
                    conteudo = match.group(1).strip()

        # === FALLBACK: EXTRAI TAGS DA PRIMEIRA QUESTÃO ===
        if not conteudo or not topico:
            list_tags = soup.find('ul', class_='list-tags')
            if list_tags:
                links = list_tags.find_all('a', href=True)
                for link in links:
                    href = link.get('href', '')
                    texto = link.get_text(strip=True)
                    # Pula links genéricos
                    if not texto or texto in ['Sugira', 'Exibir tags']:
                        continue
                    # Se tem subcat2 no link, é tópico
                    if 'subcat2=' in href and not topico:
                        topico = texto
                    # Se tem subcat mas não subcat2, é conteúdo
                    elif 'subcat=' in href and 'subcat2=' not in href and not conteudo:
                        conteudo = texto

        self.conteudo = html.unescape(conteudo) if conteudo else ""
        self.topico = html.unescape(topico) if topico else ""

        if self.conteudo or self.topico:
            print(f"Filtros detectados - Conteúdo: {self.conteudo or 'N/A'}, Tópico: {self.topico or 'N/A'}")

    def scrape_paginas(self, url_base, num_paginas=1):
        """
        Faz scraping de múltiplas páginas.
        Se URL tem inicio=X, faz páginas com inicio=X, X+1, X+2...
        """
        self.todas_questoes = []

        # Pega o valor inicial de 'inicio' da URL fornecida
        inicio_base = self._extrair_inicio_url(url_base)

        for i in range(num_paginas):
            inicio_atual = inicio_base + i
            url = self._construir_url_pagina(url_base, inicio_atual)
            print(f"\n--- Página {i+1}/{num_paginas} (inicio={inicio_atual}) ---")

            # Extrai filtros apenas na primeira página
            questoes = self._scrape_pagina(url, extrair_filtros=(i == 0))

            if questoes:
                self.todas_questoes.extend(questoes)
                print(f"Questões extraídas: {len(questoes)}")
            else:
                print("Nenhuma questão encontrada.")
                if i > 0:
                    print("Fim das questões disponíveis.")
                    break

            if i < num_paginas - 1:
                time.sleep(2)

        print(f"\n=== Total: {len(self.todas_questoes)} questões ===")
        return self.todas_questoes

    def _scrape_pagina(self, url, extrair_filtros=False):
        """Faz scraping de uma única página"""
        print(f"Acessando: {url[:100]}...")
        self.driver.get(url)

        # Aguarda carregamento
        try:
            WebDriverWait(self.driver, 15).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "[id^='d_questao_']"))
            )
        except TimeoutException:
            print("Timeout - questões não carregaram.")
            return []

        # Rola página para carregar lazy content
        self._rolar_pagina()

        html_content = self.driver.page_source

        # Extrai filtros na primeira página
        if extrair_filtros:
            self._extrair_filtros(html_content)

        # Extrai questões
        return self._extrair_questoes(html_content)

    def _rolar_pagina(self):
        """Rola a página para carregar conteúdo lazy"""
        last_height = self.driver.execute_script("return document.body.scrollHeight")

        for _ in range(5):
            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(1.5)

            new_height = self.driver.execute_script("return document.body.scrollHeight")
            if new_height == last_height:
                break
            last_height = new_height

    def _extrair_questoes(self, html_content):
        """Extrai questões do HTML"""
        soup = BeautifulSoup(html_content, 'html.parser')
        questoes = []

        # Encontra questões pelo padrão de ID
        divs = soup.find_all('div', id=re.compile(r'^d_questao_\d+$'))

        for div in divs:
            questao = self._extrair_questao(div, html_content)
            if questao and (questao.get('enunciado', {}).get('texto') or questao.get('alternativas')):
                questoes.append(questao)

        return questoes

    def _extrair_questao(self, div, html_completo=None):
        """Extrai dados de uma questão"""
        try:
            questao = {}
            questao_id = div.get('id', '').replace('d_questao_', '')
            questao['id'] = questao_id

            # === ENUNCIADO ===
            enunciado = {'texto': '', 'imagens': []}

            # Método 1: Busca no div com classe panel-body-perguntas
            panel = div.find('div', class_='panel-body-perguntas')
            if panel:
                h2 = panel.find('h2')
                if h2:
                    enunciado = self._extrair_conteudo(h2)

            # Método 2: Busca qualquer h2 com classe pergunta
            if not enunciado['texto']:
                h2 = div.find('h2', class_='pergunta')
                if h2:
                    enunciado = self._extrair_conteudo(h2)

            # Método 3: Extrai via regex do HTML bruto (fallback)
            if not enunciado['texto'] and html_completo:
                pattern = rf'd_questao_{questao_id}.*?<h2[^>]*class="pergunta[^"]*"[^>]*>(.*?)</h2>'
                match = re.search(pattern, html_completo, re.DOTALL | re.IGNORECASE)
                if match:
                    h2_html = match.group(1)
                    # Extrai texto
                    texto = re.sub(r'<[^>]+>', ' ', h2_html)
                    texto = html.unescape(texto)
                    texto = re.sub(r'\s+', ' ', texto).strip()
                    enunciado['texto'] = texto
                    # Extrai imagens
                    imgs = re.findall(r'<img[^>]+src="([^"]+)"', h2_html)
                    enunciado['imagens'] = [i for i in imgs if 'questoes_imagens' in i or 'cloudfront' in i]

            questao['enunciado'] = enunciado

            # === INSTITUIÇÃO ===
            instituicao = ''
            # Busca no panel-title-box > span (filho direto, não dentro de h3)
            title_box = div.find('div', class_='panel-title-box')
            if title_box:
                # Busca spans que são filhos diretos do title_box (não dentro de h3)
                for child in title_box.children:
                    if hasattr(child, 'name') and child.name == 'span':
                        texto = child.get_text(strip=True)
                        # Ignora se for dificuldade
                        if texto and texto not in ['Fácil', 'Médio', 'Difícil']:
                            instituicao = html.unescape(texto)
                            break

            # Fallback: Regex busca span após </h3>
            if not instituicao and html_completo:
                pattern = rf'd_questao_{questao_id}.*?panel-title-box.*?</h3>\s*<span[^>]*>(.*?)</span>'
                match = re.search(pattern, html_completo, re.DOTALL | re.IGNORECASE)
                if match:
                    instituicao = re.sub(r'<[^>]+>', '', match.group(1)).strip()
                    instituicao = html.unescape(instituicao)

            questao['instituicao'] = instituicao

            # === ALTERNATIVAS ===
            respostas_div = div.find('div', class_='respostas')
            if respostas_div:
                alternativas = []
                labels = respostas_div.find_all('label', class_='check')

                for label in labels:
                    letra_div = label.find('div', class_='div_opcoes')
                    opcao_div = label.find('div', id=lambda x: x and str(x).startswith('opcao_'))

                    if letra_div and opcao_div:
                        letra = letra_div.get_text(strip=True).replace(')', '').strip().upper()
                        conteudo = self._extrair_conteudo(opcao_div)

                        alternativas.append({
                            'letra': letra,
                            'texto': conteudo['texto'],
                            'imagens': conteudo['imagens']
                        })

                questao['alternativas'] = alternativas

            return questao

        except Exception as e:
            print(f"Erro: {e}")
            return None

    def _extrair_conteudo(self, elemento):
        """Extrai texto e imagens de um elemento"""
        resultado = {'texto': '', 'imagens': []}

        texto = elemento.get_text(separator=' ', strip=True)
        texto = html.unescape(texto)
        texto = re.sub(r'\s+', ' ', texto).strip()
        resultado['texto'] = texto

        for img in elemento.find_all('img'):
            src = img.get('src', '')
            if src and ('questoes_imagens' in src or 'cloudfront.net' in src):
                resultado['imagens'].append(src)

        return resultado


class GeradorWord:
    """Gera documento Word formatado no estilo do PDF original"""

    # Caminho padrão da logo (na mesma pasta do script)
    LOGO_PADRAO = os.path.join(os.path.dirname(__file__), "logo.png")

    def __init__(self, titulo="", logo_path=None):
        self.document = Document()
        self.titulo = titulo
        self.logo_path = logo_path or self.LOGO_PADRAO
        self.imagens_falhas = 0
        self._configurar_pagina()
        self._configurar_estilos()

    def _configurar_pagina(self):
        """Configura página A4 com duas colunas"""
        section = self.document.sections[0]

        # Tamanho A4
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)

        # Margens
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(1.5)
        section.right_margin = Cm(1.5)

    def _configurar_colunas(self, section, num_cols=2, separador=True):
        """Configura colunas com linha separadora"""
        sectPr = section._sectPr
        cols = sectPr.xpath('./w:cols')
        if cols:
            sectPr.remove(cols[0])

        cols = OxmlElement('w:cols')
        cols.set(qn('w:num'), str(num_cols))
        cols.set(qn('w:space'), '284')  # Espaço entre colunas (0.5cm)
        if separador:
            cols.set(qn('w:sep'), '1')  # Linha separadora
        sectPr.append(cols)

    def _configurar_estilos(self):
        """Configura estilos de texto com tipografia moderna"""
        styles = self.document.styles

        # Fonte principal: Calibri (moderna e legível)
        FONTE_PRINCIPAL = 'Calibri'
        FONTE_TITULO = 'Calibri Light'

        # Estilo título da questão
        if 'QuestaoTitulo' not in [s.name for s in styles]:
            style = styles.add_style('QuestaoTitulo', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = FONTE_PRINCIPAL
            style.font.size = Pt(10.5)
            style.font.bold = True
            style.paragraph_format.space_before = Pt(14)
            style.paragraph_format.space_after = Pt(4)
            style.paragraph_format.line_spacing = 1.0

        # Estilo enunciado
        if 'Enunciado' not in [s.name for s in styles]:
            style = styles.add_style('Enunciado', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = FONTE_PRINCIPAL
            style.font.size = Pt(10)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            style.paragraph_format.line_spacing = 1.15

        # Estilo alternativa
        if 'Alternativa' not in [s.name for s in styles]:
            style = styles.add_style('Alternativa', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = FONTE_PRINCIPAL
            style.font.size = Pt(10)
            style.paragraph_format.space_after = Pt(1)
            style.paragraph_format.line_spacing = 1.1
            style.paragraph_format.left_indent = Cm(0.3)  # Recuo nas alternativas

    def adicionar_cabecalho(self, conteudo="", topico=""):
        """
        Adiciona cabeçalho com logo e título dinâmico.
        A logo aparece no topo de cada página (no header do documento).
        O título é formado por Conteúdo: Tópico Específico.
        """
        # === CONFIGURA HEADER COM LOGO EM TODAS AS PÁGINAS ===
        section = self.document.sections[0]
        header = section.header
        header.is_linked_to_previous = False

        # Adiciona logo no header (centralizada)
        if os.path.exists(self.logo_path):
            p_logo = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_logo.paragraph_format.space_after = Pt(6)
            run = p_logo.add_run()
            try:
                # Processa a logo para garantir cores corretas
                logo_buffer = self._processar_logo(self.logo_path)
                # Logo com altura de ~2.5cm (aumentado)
                run.add_picture(logo_buffer, height=Cm(2.5))
            except Exception as e:
                print(f"Aviso: Não foi possível carregar a logo: {e}")
                # Fallback: texto ALTUS se logo falhar
                p_logo.clear()
                run = p_logo.add_run("ALTUS")
                run.font.name = 'Calibri Light'
                run.font.size = Pt(14)
                run.font.bold = True
        else:
            # Se não existe logo, usa texto ALTUS
            p_logo = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p_logo.add_run("ALTUS")
            run.font.name = 'Calibri Light'
            run.font.size = Pt(14)
            run.font.bold = True
            print(f"Aviso: Logo não encontrada em {self.logo_path}. Usando texto.")

        # === TÍTULO DINÂMICO: Conteúdo: Tópico ===
        titulo_texto = self.titulo
        if conteudo and topico:
            titulo_texto = f"{conteudo}: {topico}"
        elif conteudo:
            titulo_texto = conteudo
        elif topico:
            titulo_texto = topico

        if titulo_texto:
            p_titulo = self.document.add_paragraph()
            p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p_titulo.add_run(titulo_texto)
            run.font.name = 'Calibri Light'
            run.font.size = Pt(22)
            run.font.bold = True
            p_titulo.paragraph_format.space_before = Pt(10)
            p_titulo.paragraph_format.space_after = Pt(14)

        # Inicia colunas após o título
        self._iniciar_secao_colunas()

    def _iniciar_secao_colunas(self):
        """Cria nova seção com duas colunas"""
        # Adiciona quebra de seção contínua
        new_section = self.document.add_section()
        new_section.start_type = 0  # Contínua

        # Configura colunas na nova seção
        self._configurar_colunas(new_section, num_cols=2, separador=True)

        # Mantém tamanho A4 e margens
        new_section.page_width = Cm(21)
        new_section.page_height = Cm(29.7)
        new_section.top_margin = Cm(1.5)
        new_section.bottom_margin = Cm(1.5)
        new_section.left_margin = Cm(1.5)
        new_section.right_margin = Cm(1.5)

        # Vincula o header para usar o mesmo da seção anterior (logo aparece em todas as páginas)
        new_section.header.is_linked_to_previous = True

    def adicionar_questao(self, numero, questao):
        """Adiciona uma questão ao documento com links de imagem legíveis para o Gemini"""
        # Título da questão com instituição em estilo diferenciado
        instituicao = questao.get('instituicao', '')

        p_titulo = self.document.add_paragraph(style='QuestaoTitulo')

        # Número da questão em negrito
        run_num = p_titulo.add_run(f"QUESTÃO {numero}")
        run_num.font.bold = True
        run_num.font.name = 'Calibri'
        run_num.font.size = Pt(10.5)

        # Instituição
        if instituicao:
            run_inst = p_titulo.add_run(f"  ({instituicao})")
            run_inst.font.bold = False
            run_inst.font.name = 'Calibri'
            run_inst.font.size = Pt(9)
            run_inst.font.color.rgb = self._hex_to_rgb("555555")

        # Enunciado
        enunciado = questao.get('enunciado', {})
        texto = enunciado.get('texto', '')
        if texto:
            self.document.add_paragraph(texto, style='Enunciado')

        # --- MODIFICAÇÃO AQUI: Inserir URL oculta para o Buscador ler ---
        for url in enunciado.get('imagens', []):
            # Adiciona tag que o buscadorGabarito vai ler: [[IMG:url]]
            # Colocamos tamanho 1 e cor branca para não atrapalhar a leitura humana
            p_link = self.document.add_paragraph()
            run_link = p_link.add_run(f"[[IMG:{url}]]")
            run_link.font.size = Pt(1) 
            run_link.font.color.rgb = self._hex_to_rgb("FFFFFF") 
            
            # Adiciona a imagem visualmente
            self._adicionar_imagem(url)

        # Alternativas
        for alt in questao.get('alternativas', []):
            letra = alt.get('letra', '')
            texto_alt = alt.get('texto', '')

            p_alt = self.document.add_paragraph(style='Alternativa')
            run_letra = p_alt.add_run(f"{letra}) ")
            run_letra.font.bold = True
            run_letra.font.name = 'Calibri'
            
            run_texto = p_alt.add_run(texto_alt)
            run_texto.font.name = 'Calibri'

            # Imagens nas alternativas
            for url in alt.get('imagens', []):
                # Tag oculta também nas alternativas
                p_link = self.document.add_paragraph()
                run_link = p_link.add_run(f"[[IMG:{url}]]")
                run_link.font.size = Pt(1)
                run_link.font.color.rgb = self._hex_to_rgb("FFFFFF")
                
                self._adicionar_imagem(url)

        self._adicionar_linha_separadora()

    def _adicionar_linha_separadora(self):
        """Adiciona linha horizontal curta e centralizada após a questão"""
        p = self.document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)

        # Linha curta usando caracteres (mais elegante e com largura controlada)
        run = p.add_run("─" * 20)  # Linha de ~3cm centralizada
        run.font.name = 'Calibri'
        run.font.size = Pt(8)
        run.font.color.rgb = self._hex_to_rgb("AAAAAA")  # Cinza claro

    def _adicionar_imagem(self, url):
        """Baixa e adiciona imagem com tamanho limitado para colunas"""
        try:
            headers = {'User-Agent': 'Mozilla/5.0'}
            response = requests.get(url, timeout=15, headers=headers)
            response.raise_for_status()

            img_bytes = BytesIO(response.content)
            img = Image.open(img_bytes)

            if img.mode in ('RGBA', 'P'):
                img = img.convert('RGB')

            # Redimensiona para caber na coluna (máx 250px)
            width, height = img.size
            max_width = 250
            if width > max_width:
                ratio = max_width / width
                img = img.resize((int(width * ratio), int(height * ratio)), Image.Resampling.LANCZOS)

            buffer = BytesIO()
            img.save(buffer, format='PNG')
            buffer.seek(0)

            p = self.document.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run()
            # Largura máxima de 3 polegadas (cabe na coluna)
            run.add_picture(buffer, width=Inches(2.8))

        except:
            self.imagens_falhas += 1

    def adicionar_gabarito(self, num_questoes, respostas=None):
        """
        Adiciona gabarito ao final no estilo Azul Marinho e Branco.

        Args:
            num_questoes: Número total de questões
            respostas: Dict opcional {numero: letra} com as respostas (ex: {1: 'C', 2: 'A'})
        """
        if respostas is None:
            respostas = {}

        # Nova seção para gabarito (uma coluna)
        new_section = self.document.add_section()
        new_section.start_type = 2  # Nova página

        # Uma coluna para o gabarito
        self._configurar_colunas(new_section, num_cols=1, separador=False)

        new_section.page_width = Cm(21)
        new_section.page_height = Cm(29.7)
        new_section.top_margin = Cm(2)
        new_section.bottom_margin = Cm(2)
        new_section.left_margin = Cm(2)
        new_section.right_margin = Cm(2)

        # Cor azul marinho
        AZUL_MARINHO = "001F3F"

        # Calcula número de linhas (pares: números + respostas)
        linhas_dados = (num_questoes + 9) // 10
        total_linhas = 1 + (linhas_dados * 2)  # 1 cabeçalho + pares de linhas

        # Cria tabela
        table = self.document.add_table(rows=total_linhas, cols=10)
        table.style = 'Table Grid'

        # === CABEÇALHO MESCLADO (Linha 0) ===
        header_row = table.rows[0]
        # Mescla todas as células da primeira linha
        first_cell = header_row.cells[0]
        last_cell = header_row.cells[9]
        first_cell.merge(last_cell)

        # Estiliza célula mesclada
        merged_cell = header_row.cells[0]
        self._estilizar_celula(merged_cell, "GABARITO", AZUL_MARINHO, "FFFFFF", bold=True, font_size=14)

        # === LINHAS DE DADOS ===
        for i in range(linhas_dados):
            row_num_idx = 1 + (i * 2)      # Linha de números (ímpar após cabeçalho)
            row_resp_idx = 2 + (i * 2)     # Linha de respostas (par após cabeçalho)

            row_num = table.rows[row_num_idx]
            row_resp = table.rows[row_resp_idx]

            for j in range(10):
                num_questao = i * 10 + j + 1

                if num_questao <= num_questoes:
                    # Célula do número - Azul marinho com fonte branca
                    self._estilizar_celula(
                        row_num.cells[j],
                        f"{num_questao:02d}",
                        AZUL_MARINHO,
                        "FFFFFF",
                        bold=False
                    )

                    # Célula da resposta - Branco com fonte preta
                    resposta = respostas.get(num_questao, "-")
                    self._estilizar_celula(
                        row_resp.cells[j],
                        resposta,
                        "FFFFFF",
                        "000000",
                        bold=False
                    )
                else:
                    # Células vazias para questões que não existem
                    self._estilizar_celula(row_num.cells[j], "", AZUL_MARINHO, "FFFFFF")
                    self._estilizar_celula(row_resp.cells[j], "", "FFFFFF", "000000")

    def _estilizar_celula(self, celula, texto, cor_fundo, cor_fonte, bold=False, font_size=11):
        """
        Estiliza uma célula da tabela de gabarito.

        Args:
            celula: Célula da tabela
            texto: Texto a inserir
            cor_fundo: Cor de fundo em hex (sem #)
            cor_fonte: Cor da fonte em hex (sem #)
            bold: Se o texto deve ser negrito
            font_size: Tamanho da fonte em pontos
        """
        # Limpa e adiciona texto
        celula.text = ""
        p = celula.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        run = p.add_run(texto)
        run.font.name = 'Arial'
        run.font.size = Pt(font_size)
        run.font.bold = bold

        # Cor da fonte
        run.font.color.rgb = self._hex_to_rgb(cor_fonte)

        # Alinhamento vertical centralizado
        tc = celula._tc
        tcPr = tc.get_or_add_tcPr()

        # Alinhamento vertical
        vAlign = OxmlElement('w:vAlign')
        vAlign.set(qn('w:val'), 'center')
        tcPr.append(vAlign)

        # Cor de fundo
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), cor_fundo)
        tcPr.append(shd)

    def _hex_to_rgb(self, hex_color):
        """Converte cor hex para RGBColor"""
        from docx.shared import RGBColor
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        return RGBColor(r, g, b)

    def _processar_logo(self, logo_path):
        """
        Processa a logo para garantir cores corretas no Word.
        - Converte RGBA para RGB com fundo branco
        - Converte CMYK para RGB
        - Mantém qualidade original
        """
        img = Image.open(logo_path)

        # Se tem canal alpha (transparência), compõe com fundo branco
        if img.mode in ('RGBA', 'LA', 'PA'):
            # Cria fundo branco
            background = Image.new('RGB', img.size, (255, 255, 255))
            # Compõe a imagem sobre o fundo branco
            if img.mode == 'RGBA':
                background.paste(img, mask=img.split()[3])  # Usa canal alpha como máscara
            else:
                background.paste(img, mask=img.convert('RGBA').split()[3])
            img = background
        elif img.mode == 'P':
            # Imagem com paleta - converte para RGB
            img = img.convert('RGB')
        elif img.mode == 'CMYK':
            # Converte CMYK para RGB
            img = img.convert('RGB')
        elif img.mode != 'RGB':
            # Qualquer outro modo, converte para RGB
            img = img.convert('RGB')

        # Salva em buffer PNG de alta qualidade
        buffer = BytesIO()
        img.save(buffer, format='PNG', optimize=False)
        buffer.seek(0)
        return buffer

    def salvar(self, caminho):
        """Salva o documento"""
        self.document.save(caminho)
        print(f"\nDocumento salvo: {caminho}")
        if self.imagens_falhas > 0:
            print(f"Aviso: {self.imagens_falhas} imagens não carregaram")


def main():
    """Função principal"""
    print("=" * 60)
    print("   SCRAPER DE QUESTÕES - ESTUDA.COM")
    print("=" * 60)
    print()

    # Apenas URL e número de páginas
    url = input("Cole a URL com os filtros:\n> ").strip()
    if not url:
        print("URL não fornecida.")
        return

    num_paginas = input("\nQuantas páginas? [1]: ").strip()
    num_paginas = int(num_paginas) if num_paginas.isdigit() else 1

    print("\n" + "=" * 60)

    scraper = ScraperQuestoes()

    try:
        scraper.iniciar()
        questoes = scraper.scrape_paginas(url, num_paginas)

        if not questoes:
            print("\nNenhuma questão extraída!")
            return

        # Obtém conteúdo e tópico extraídos da página
        conteudo = scraper.conteudo
        topico = scraper.topico

        print("\nGerando documento...")
        gerador = GeradorWord()

        # Adiciona cabeçalho com logo e título dinâmico (Conteúdo: Tópico)
        gerador.adicionar_cabecalho(conteudo=conteudo, topico=topico)

        for i, questao in enumerate(questoes, 1):
            print(f"Questão {i}/{len(questoes)}...", end='\r')
            gerador.adicionar_questao(i, questao)

        print()
        gerador.adicionar_gabarito(len(questoes))

        # Nome do arquivo baseado no conteúdo/tópico ou timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if conteudo and topico:
            # Remove caracteres inválidos para nome de arquivo
            nome_base = f"{conteudo}_{topico}".replace(":", "").replace("/", "_").replace("\\", "_")
            nome_base = re.sub(r'[<>"|?*]', '', nome_base)[:50]  # Limita tamanho
            arquivo_saida = f"{nome_base}_{timestamp}.docx"
        else:
            arquivo_saida = f"lista_exercicios_{timestamp}.docx"

        gerador.salvar(arquivo_saida)

        print("\n" + "=" * 60)
        print(f"CONCLUÍDO! {len(questoes)} questões.")
        print("=" * 60)

    finally:
        scraper.fechar()


if __name__ == "__main__":
    main()
