# -*- coding: utf-8 -*-
"""
Scraper de Questões - Estuda.com
Correção Final:
- Ajuste na paginação: O parâmetro 'inicio' é tratado como número de página (passo 1).
- Mantém a resolução automática de gabarito.
- Mantém a rolagem gradual para carregamento (lazy loading).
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
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from PIL import Image
import html

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException, NoSuchElementException, ElementClickInterceptedException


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
        """Extrai Conteúdo e Tópico Específico dos filtros da página"""
        soup = BeautifulSoup(html_content, 'html.parser')
        parsed = urlparse(self.driver.current_url)
        params = parse_qs(parsed.query)

        conteudo = ""
        topico = ""
        disciplina = ""

        h1 = soup.find('h1')
        if h1:
            link = h1.find('a')
            if link:
                disciplina = link.get_text(strip=True)

        subcat_values = params.get('subcat', params.get('subcat[]', []))
        if subcat_values:
            subcat_value = subcat_values[0] if isinstance(subcat_values, list) else subcat_values
            select_conteudo = soup.find('select', id='subcat1')
            if select_conteudo:
                option = select_conteudo.find('option', value=str(subcat_value))
                if option:
                    conteudo = option.get_text(strip=True)

        subcat2_values = params.get('subcat2', params.get('subcat2[]', []))
        if subcat2_values:
            subcat2_value = subcat2_values[0] if isinstance(subcat2_values, list) else subcat2_values
            select_topico = soup.find('select', id='subcat2')
            if select_topico:
                option = select_topico.find('option', value=str(subcat2_value))
                if option:
                    topico = option.get_text(strip=True)

        if not conteudo and disciplina:
            conteudo = disciplina
        if not conteudo:
            title = soup.find('title')
            if title:
                title_text = title.get_text(strip=True)
                match = re.search(r'Questões\s+de\s+(.+?)\s*\|', title_text)
                if match:
                    conteudo = match.group(1).strip()
        
        self.conteudo = html.unescape(conteudo) if conteudo else ""
        self.topico = html.unescape(topico) if topico else ""

        if self.conteudo or self.topico:
            print(f"Filtros detectados - Conteúdo: {self.conteudo or 'N/A'}, Tópico: {self.topico or 'N/A'}")

    def scrape_paginas(self, url_base, num_paginas=1):
        """
        Faz scraping de múltiplas páginas tratando 'inicio' como PAGINAÇÃO (1, 2, 3...)
        """
        self.todas_questoes = []
        inicio_base = self._extrair_inicio_url(url_base)
        
        # Se a URL não tiver inicio, ou for 0, assumimos página 1
        if inicio_base <= 0:
            inicio_base = 1

        for i in range(num_paginas):
            # LÓGICA CORRIGIDA: Apenas incrementa +1 para cada página
            inicio_atual = inicio_base + i
            
            url = self._construir_url_pagina(url_base, inicio_atual)
            print(f"\n--- Página {i+1}/{num_paginas} (inicio={inicio_atual}) ---")

            questoes = self._scrape_pagina(url, extrair_filtros=(i == 0))

            if questoes:
                self.todas_questoes.extend(questoes)
                print(f"Questões extraídas nesta página: {len(questoes)}")
            else:
                print("Nenhuma questão encontrada nesta página.")
                if i > 0:
                    print("Fim das questões disponíveis.")
                    break

            if i < num_paginas - 1:
                time.sleep(2)

        print(f"\n=== Total Geral: {len(self.todas_questoes)} questões ===")
        return self.todas_questoes

    def _scrape_pagina(self, url, extrair_filtros=False):
        """Faz scraping de uma única página"""
        print(f"Acessando: {url[:80]}...")
        self.driver.get(url)

        try:
            WebDriverWait(self.driver, 15).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "[id^='d_questao_']"))
            )
        except TimeoutException:
            print("Timeout - questões não carregaram.")
            return []

        self._rolar_pagina_gradual()
        self._resolver_questoes()
        
        html_content = self.driver.page_source

        if extrair_filtros:
            self._extrair_filtros(html_content)

        return self._extrair_questoes(html_content)

    def _rolar_pagina_gradual(self):
        """Rola a página gradualmente"""
        print("Rolando página...")
        last_height = self.driver.execute_script("return document.body.scrollHeight")
        
        current_scroll = 0
        while current_scroll < last_height:
            current_scroll += 300
            self.driver.execute_script(f"window.scrollTo(0, {current_scroll});")
            time.sleep(0.15) 
            
            new_height = self.driver.execute_script("return document.body.scrollHeight")
            if new_height > last_height:
                last_height = new_height

        self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(1)

    def _resolver_questoes(self):
        """Responde as questões para liberar o gabarito"""
        print("Resolvendo questões...")
        try:
            questoes_elements = self.driver.find_elements(By.CSS_SELECTOR, "[id^='d_questao_']")
            
            count_resolvidas = 0
            for q_elem in questoes_elements:
                try:
                    classes = q_elem.get_attribute("class")
                    if "respondida" in classes or "certa" in classes or "errada" in classes:
                        continue
                    
                    try:
                        alternativa = q_elem.find_element(By.CSS_SELECTOR, "label.check")
                    except NoSuchElementException:
                        continue 

                    self.driver.execute_script("arguments[0].scrollIntoView({block: 'center', inline: 'nearest'});", alternativa)
                    time.sleep(0.2)
                    self.driver.execute_script("arguments[0].click();", alternativa)
                    
                    try:
                        btn_responder = q_elem.find_element(By.XPATH, ".//button[contains(text(), 'Responder')]")
                        self.driver.execute_script("arguments[0].click();", btn_responder)
                        count_resolvidas += 1
                        time.sleep(1.0)
                    except NoSuchElementException:
                        pass
                    
                except Exception:
                    continue
            
            if count_resolvidas > 0:
                print(f"Gabaritos revelados: {count_resolvidas}")
                time.sleep(1.5) 
                
        except Exception as e:
            print(f"Erro na resolução: {e}")

    def _extrair_questoes(self, html_content):
        soup = BeautifulSoup(html_content, 'html.parser')
        questoes = []
        divs = soup.find_all('div', id=re.compile(r'^d_questao_\d+$'))

        for div in divs:
            questao = self._extrair_questao(div, html_content)
            if questao and (questao.get('enunciado', {}).get('texto') or questao.get('alternativas')):
                questoes.append(questao)

        return questoes

    def _extrair_questao(self, div, html_completo=None):
        try:
            questao = {}
            questao_id = div.get('id', '').replace('d_questao_', '')
            questao['id'] = questao_id

            enunciado = {'texto': '', 'imagens': []}
            panel = div.find('div', class_='panel-body-perguntas')
            if panel:
                h2 = panel.find('h2')
                if h2:
                    enunciado = self._extrair_conteudo(h2)

            if not enunciado['texto']:
                h2 = div.find('h2', class_='pergunta')
                if h2:
                    enunciado = self._extrair_conteudo(h2)

            if not enunciado['texto'] and html_completo:
                pattern = rf'd_questao_{questao_id}.*?<h2[^>]*class="pergunta[^"]*"[^>]*>(.*?)</h2>'
                match = re.search(pattern, html_completo, re.DOTALL | re.IGNORECASE)
                if match:
                    h2_html = match.group(1)
                    texto = re.sub(r'<[^>]+>', ' ', h2_html)
                    texto = html.unescape(texto)
                    texto = re.sub(r'\s+', ' ', texto).strip()
                    enunciado['texto'] = texto
                    imgs = re.findall(r'<img[^>]+src="([^"]+)"', h2_html)
                    enunciado['imagens'] = [i for i in imgs if 'questoes_imagens' in i or 'cloudfront' in i]

            questao['enunciado'] = enunciado

            instituicao = ''
            title_box = div.find('div', class_='panel-title-box')
            if title_box:
                for child in title_box.children:
                    if hasattr(child, 'name') and child.name == 'span':
                        texto = child.get_text(strip=True)
                        if texto and texto not in ['Fácil', 'Médio', 'Difícil']:
                            instituicao = html.unescape(texto)
                            break
            
            if not instituicao and html_completo:
                pattern = rf'd_questao_{questao_id}.*?panel-title-box.*?</h3>\s*<span[^>]*>(.*?)</span>'
                match = re.search(pattern, html_completo, re.DOTALL | re.IGNORECASE)
                if match:
                    instituicao = re.sub(r'<[^>]+>', '', match.group(1)).strip()
                    instituicao = html.unescape(instituicao)

            questao['instituicao'] = instituicao

            respostas_div = div.find('div', class_='respostas')
            gabarito_encontrado = None

            if respostas_div:
                alternativas = []
                labels = respostas_div.find_all('label', class_='check')

                for label in labels:
                    letra_div = label.find('div', class_='div_opcoes')
                    opcao_div = label.find('div', id=lambda x: x and str(x).startswith('opcao_'))

                    if letra_div and opcao_div:
                        letra = letra_div.get_text(strip=True).replace(')', '').strip().upper()
                        conteudo = self._extrair_conteudo(opcao_div)
                        
                        classes_css = set(letra_div.get('class', []) + opcao_div.get('class', []) + label.get('class', []))
                        classes_str = ' '.join(classes_css).lower()
                        
                        indicadores = ['certa', 'correta', 'correct', 'success', 'gabarito', 'bg-success', 'text-success']
                        if any(ind in classes_str for ind in indicadores):
                            gabarito_encontrado = letra
                        
                        style_attr = opcao_div.get('style', '').lower()
                        if 'green' in style_attr or '#008000' in style_attr:
                            gabarito_encontrado = letra

                        alternativas.append({
                            'letra': letra,
                            'texto': conteudo['texto'],
                            'imagens': conteudo['imagens']
                        })

                questao['alternativas'] = alternativas
            
            questao['gabarito'] = gabarito_encontrado
            return questao

        except Exception as e:
            print(f"Erro na extração da questão: {e}")
            return None

    def _extrair_conteudo(self, elemento):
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
    """Gera documento Word formatado"""
    
    LOGO_PADRAO = os.path.join(os.path.dirname(__file__), "logo.png")

    def __init__(self, titulo="", logo_path=None):
        self.document = Document()
        self.titulo = titulo
        self.logo_path = logo_path or self.LOGO_PADRAO
        self.imagens_falhas = 0
        self._configurar_pagina()
        self._configurar_estilos()

    def _configurar_pagina(self):
        section = self.document.sections[0]
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(1.5)
        section.right_margin = Cm(1.5)

    def _configurar_colunas(self, section, num_cols=2, separador=True):
        sectPr = section._sectPr
        cols = sectPr.xpath('./w:cols')
        if cols:
            sectPr.remove(cols[0])

        cols = OxmlElement('w:cols')
        cols.set(qn('w:num'), str(num_cols))
        cols.set(qn('w:space'), '284')
        if separador:
            cols.set(qn('w:sep'), '1')
        sectPr.append(cols)

    def _configurar_estilos(self):
        styles = self.document.styles
        FONTE_PRINCIPAL = 'Calibri'

        if 'QuestaoTitulo' not in [s.name for s in styles]:
            style = styles.add_style('QuestaoTitulo', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = FONTE_PRINCIPAL
            style.font.size = Pt(10.5)
            style.font.bold = True
            style.paragraph_format.space_before = Pt(14)
            style.paragraph_format.space_after = Pt(4)
            style.paragraph_format.line_spacing = 1.0

        if 'Enunciado' not in [s.name for s in styles]:
            style = styles.add_style('Enunciado', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = FONTE_PRINCIPAL
            style.font.size = Pt(10)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            style.paragraph_format.line_spacing = 1.15

        if 'Alternativa' not in [s.name for s in styles]:
            style = styles.add_style('Alternativa', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = FONTE_PRINCIPAL
            style.font.size = Pt(10)
            style.paragraph_format.space_after = Pt(1)
            style.paragraph_format.line_spacing = 1.1
            style.paragraph_format.left_indent = Cm(0.3)

    def adicionar_cabecalho(self, conteudo="", topico=""):
        section = self.document.sections[0]
        header = section.header
        header.is_linked_to_previous = False

        if os.path.exists(self.logo_path):
            p_logo = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_logo.paragraph_format.space_after = Pt(6)
            run = p_logo.add_run()
            try:
                logo_buffer = self._processar_logo(self.logo_path)
                run.add_picture(logo_buffer, height=Cm(2.5))
            except Exception as e:
                p_logo.clear()
                run = p_logo.add_run("ALTUS")
                run.font.name = 'Calibri Light'
                run.font.size = Pt(14)
                run.font.bold = True
        else:
            p_logo = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p_logo.add_run("ALTUS")
            run.font.name = 'Calibri Light'
            run.font.size = Pt(14)
            run.font.bold = True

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

        self._iniciar_secao_colunas()

    def _iniciar_secao_colunas(self):
        new_section = self.document.add_section()
        new_section.start_type = 0  
        self._configurar_colunas(new_section, num_cols=2, separador=True)
        new_section.header.is_linked_to_previous = True
        
        new_section.page_width = Cm(21)
        new_section.page_height = Cm(29.7)
        new_section.top_margin = Cm(1.5)
        new_section.bottom_margin = Cm(1.5)
        new_section.left_margin = Cm(1.5)
        new_section.right_margin = Cm(1.5)

    def adicionar_questao(self, numero, questao):
        instituicao = questao.get('instituicao', '')
        p_titulo = self.document.add_paragraph(style='QuestaoTitulo')

        run_num = p_titulo.add_run(f"QUESTÃO {numero}")
        run_num.font.bold = True
        run_num.font.name = 'Calibri'
        
        if instituicao:
            run_inst = p_titulo.add_run(f"  ({instituicao})")
            run_inst.font.bold = False
            run_inst.font.name = 'Calibri'
            run_inst.font.size = Pt(9)
            run_inst.font.color.rgb = self._hex_to_rgb("555555")

        enunciado = questao.get('enunciado', {})
        texto = enunciado.get('texto', '')
        if texto:
            self.document.add_paragraph(texto, style='Enunciado')

        for url in enunciado.get('imagens', []):
            p_link = self.document.add_paragraph()
            run_link = p_link.add_run(f"[[IMG:{url}]]")
            run_link.font.size = Pt(1) 
            run_link.font.color.rgb = self._hex_to_rgb("FFFFFF") 
            self._adicionar_imagem(url)

        for alt in questao.get('alternativas', []):
            letra = alt.get('letra', '')
            texto_alt = alt.get('texto', '')

            p_alt = self.document.add_paragraph(style='Alternativa')
            run_letra = p_alt.add_run(f"{letra}) ")
            run_letra.font.bold = True
            run_letra.font.name = 'Calibri'
            
            run_texto = p_alt.add_run(texto_alt)
            run_texto.font.name = 'Calibri'

            for url in alt.get('imagens', []):
                p_link = self.document.add_paragraph()
                run_link = p_link.add_run(f"[[IMG:{url}]]")
                run_link.font.size = Pt(1)
                run_link.font.color.rgb = self._hex_to_rgb("FFFFFF")
                self._adicionar_imagem(url)

        self._adicionar_linha_separadora()

    def _adicionar_linha_separadora(self):
        p = self.document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run("─" * 20)
        run.font.name = 'Calibri'
        run.font.size = Pt(8)
        run.font.color.rgb = self._hex_to_rgb("AAAAAA")

    def _adicionar_imagem(self, url):
        try:
            headers = {'User-Agent': 'Mozilla/5.0'}
            response = requests.get(url, timeout=15, headers=headers)
            response.raise_for_status()
            img = Image.open(BytesIO(response.content))
            
            if img.mode != 'RGB': img = img.convert('RGB')
            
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
            run.add_picture(buffer, width=Inches(2.8))
        except:
            self.imagens_falhas += 1

    def adicionar_gabarito(self, num_questoes, respostas=None):
        if respostas is None: respostas = {}
        
        new_section = self.document.add_section()
        new_section.start_type = 2 
        self._configurar_colunas(new_section, num_cols=1, separador=False)
        
        new_section.page_width = Cm(21)
        new_section.page_height = Cm(29.7)
        new_section.top_margin = Cm(2)
        new_section.bottom_margin = Cm(2)
        new_section.left_margin = Cm(2)
        new_section.right_margin = Cm(2)

        AZUL_MARINHO = "001F3F"
        linhas_dados = (num_questoes + 9) // 10
        total_linhas = 1 + (linhas_dados * 2)

        table = self.document.add_table(rows=total_linhas, cols=10)
        table.style = 'Table Grid'

        header_row = table.rows[0]
        first_cell = header_row.cells[0]
        last_cell = header_row.cells[9]
        first_cell.merge(last_cell)
        self._estilizar_celula(header_row.cells[0], "GABARITO", AZUL_MARINHO, "FFFFFF", bold=True, font_size=14)

        for i in range(linhas_dados):
            row_num = table.rows[1 + (i * 2)]
            row_resp = table.rows[2 + (i * 2)]

            for j in range(10):
                num_questao = i * 10 + j + 1
                if num_questao <= num_questoes:
                    self._estilizar_celula(row_num.cells[j], f"{num_questao:02d}", AZUL_MARINHO, "FFFFFF")
                    self._estilizar_celula(row_resp.cells[j], respostas.get(num_questao, "-"), "FFFFFF", "000000")
                else:
                    self._estilizar_celula(row_num.cells[j], "", AZUL_MARINHO, "FFFFFF")
                    self._estilizar_celula(row_resp.cells[j], "", "FFFFFF", "000000")

    def _estilizar_celula(self, celula, texto, cor_fundo, cor_fonte, bold=False, font_size=11):
        celula.text = ""
        p = celula.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(texto)
        run.font.name = 'Arial'
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = self._hex_to_rgb(cor_fonte)
        
        tcPr = celula._tc.get_or_add_tcPr()
        vAlign = OxmlElement('w:vAlign')
        vAlign.set(qn('w:val'), 'center')
        tcPr.append(vAlign)
        
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), cor_fundo)
        tcPr.append(shd)

    def _hex_to_rgb(self, hex_color):
        from docx.shared import RGBColor
        return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))

    def _processar_logo(self, logo_path):
        img = Image.open(logo_path)
        if img.mode != 'RGB': img = img.convert('RGB')
        buffer = BytesIO()
        img.save(buffer, format='PNG')
        buffer.seek(0)
        return buffer

    def salvar(self, caminho):
        self.document.save(caminho)
        print(f"\nDocumento salvo: {caminho}")


def main():
    print("=" * 60)
    print("   SCRAPER DE QUESTÕES - ESTUDA.COM")
    print("=" * 60)

    url = input("Cole a URL com os filtros:\n> ").strip()
    if not url: return

    num_paginas = int(input("\nQuantas páginas? [1]: ").strip() or 1)
    print("\n" + "=" * 60)

    scraper = ScraperQuestoes()
    try:
        scraper.iniciar()
        questoes = scraper.scrape_paginas(url, num_paginas)

        if not questoes:
            print("\nNenhuma questão extraída!")
            return

        print("\nGerando documento...")
        gerador = GeradorWord()
        gerador.adicionar_cabecalho(conteudo=scraper.conteudo, topico=scraper.topico)

        gabarito = {}
        for i, questao in enumerate(questoes, 1):
            print(f"Questão {i}/{len(questoes)}...", end='\r')
            gerador.adicionar_questao(i, questao)
            if questao.get('gabarito'):
                gabarito[i] = questao['gabarito']

        print()
        gerador.adicionar_gabarito(len(questoes), gabarito)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if scraper.conteudo:
            nome_base = f"{scraper.conteudo}_{scraper.topico}".replace(":", "").replace("/", "_")
            nome_base = re.sub(r'[<>"|?*]', '', nome_base)[:50]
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