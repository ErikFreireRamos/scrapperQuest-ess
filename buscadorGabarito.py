# -*- coding: utf-8 -*-
"""
Buscador de Gabarito v3.1 - Prioridade Search + Fallback Vision
Prioriza encontrar o gabarito oficial. Se falhar, usa análise de imagem.
"""

import os
import re
import time
import requests
from io import BytesIO
from PIL import Image
from docx import Document
from google import genai
from google.genai import types

# --- CONFIGURAÇÃO ---
CHAVE_API = "AIzaSyBErlrp-VdASjny-osES2J7gZng1fQ_B3A"
INTERVALO_REQUISICOES = 5
DEBUG = True  # Sempre mostrar detalhes


def inicializar_cliente():
    """Inicializa o cliente Gemini"""
    return genai.Client(api_key=CHAVE_API)


def encontrar_modelo():
    """Retorna o modelo a ser usado"""
    return "gemini-2.5-pro"  # Modelo estável com Google Search e Vision


def ler_questoes_docx(caminho):
    """
    Lê o DOCX e extrai texto + URLs das imagens ocultas.
    """
    if not os.path.exists(caminho):
        print(f"Arquivo não encontrado: {caminho}")
        return []

    doc = Document(caminho)
    # Pega todo o texto, incluindo os links ocultos [[IMG:...]]
    texto_completo = "\n".join(p.text.strip() for p in doc.paragraphs if p.text.strip())

    if DEBUG:
        print("\n[DEBUG] Leitura inicial concluída. Buscando questões...")

    # Regex para separar as questões
    padrao = r'QUESTÃO\s+(\d+)\s*(?:\(([^)]+)\))?\s*(.*?)(?=QUESTÃO\s+\d+|GABARITO|$)'
    matches = re.findall(padrao, texto_completo, re.DOTALL | re.IGNORECASE)

    questoes = []
    for numero, instituicao, texto_bruto in matches:
        # 1. Extrai as URLs das imagens encontradas neste bloco de texto
        imagens_urls = re.findall(r'\[\[IMG:(.*?)\]\]', texto_bruto)
        
        # 2. Limpa o texto (remove os links das imagens e linhas decorativas)
        texto_limpo = re.sub(r'\[\[IMG:.*?\]\]', '', texto_bruto).strip()
        texto_limpo = re.sub(r'─+', '', texto_limpo)

        # Separa enunciado e alternativas
        # Tenta achar onde começam as alternativas (A) ...)
        split_alt = re.split(r'\s+(?=[A-E]\))', texto_limpo, maxsplit=1)
        enunciado = split_alt[0].strip() if split_alt else texto_limpo
        
        alternativas = {}
        alt_matches = re.findall(r'([A-E])\)\s*([^A-E\)]+?)(?=\s*[A-E]\)|$)', texto_limpo, re.DOTALL)
        for letra, conteudo in alt_matches:
            alternativas[letra] = conteudo.strip()

        questoes.append({
            'numero': int(numero),
            'instituicao': instituicao.strip(),
            'enunciado': enunciado,
            'alternativas': alternativas,
            'imagens': imagens_urls,  # Lista de URLs para baixar
            'texto_completo': texto_limpo
        })
        
        if DEBUG:
            print(f"  Questão {numero} lida (Imagens: {len(imagens_urls)})")
    
    return questoes


def buscar_gabarito(client, modelo, questao):
    """
    Busca o gabarito priorizando o Google Search.
    Usa imagem como fallback/auxílio.
    """
    numero = questao['numero']
    urls = questao['imagens']
    
    # Formata alternativas
    txt_alts = "\n".join([f"{k}) {v}" for k, v in questao['alternativas'].items()])
    
    # --- PROMPT REFINADO COM PRIORIDADE DE BUSCA ---
    prompt = f"""
Sua tarefa principal é ENCONTRAR O GABARITO OFICIAL desta questão na internet usando o Google Search.

QUESTÃO {numero}:
{questao['enunciado']}

ALTERNATIVAS:
{txt_alts}

INSTRUÇÕES DE PRIORIDADE:
1. USE O GOOGLE SEARCH: Pesquise trechos do enunciado para encontrar a prova original ou sites de resolução.
2. SE ENCONTRAR ONLINE: Baseie sua resposta no gabarito oficial encontrado.
3. SE NÃO ENCONTRAR (FALLBACK): Resolva a questão utilizando seu conhecimento e as IMAGENS fornecidas (se houver). As imagens contêm gráficos ou figuras essenciais para a resolução quando o texto não é suficiente.

Responda APENAS com a letra da alternativa correta. Sem explicações.
Exemplo: A
"""

    # Lista de conteúdos (Texto + Imagens)
    conteudo_payload = [prompt]

    # Baixa imagens se existirem
    if urls:
        print(f"  [Q{numero}] Baixando {len(urls)} imagens para auxiliar na resolução...")
        for url in urls:
            try:
                # Headers ajudam a evitar bloqueio em alguns CDNs
                resp = requests.get(url, timeout=5, headers={'User-Agent': 'Mozilla/5.0'})
                if resp.status_code == 200:
                    img_bytes = BytesIO(resp.content)
                    img_obj = Image.open(img_bytes)
                    conteudo_payload.append(img_obj)
                else:
                    print(f"    Falha HTTP {resp.status_code} na imagem: {url}")
            except Exception as e:
                print(f"    Erro ao baixar imagem: {e}")

    print(f"\n[Processando Q{numero} - Search + Vision...]")
    
    try:
        response = client.models.generate_content(
            model=modelo,
            contents=conteudo_payload,
            config=types.GenerateContentConfig(
                tools=[types.Tool(google_search=types.GoogleSearch())], # Garante acesso à busca
                temperature=0.1 # Temperatura baixa para ser preciso
            )
        )

        if response.text:
            resp_limpa = response.text.strip().upper()
            print(f"  Resposta do Gemini: {resp_limpa}")
            
            # Extrai apenas a letra (lógica robusta)
            # 1. Tenta achar letra isolada " A " ou no início "A."
            match = re.search(r'\b([A-E])\b', resp_limpa)
            if match:
                return match.group(1)
            
            # 2. Se falhar, pega a primeira letra que aparecer
            for char in resp_limpa:
                if char in 'ABCDE': return char

            return "?"
            
    except Exception as e:
        print(f"  Erro API: {e}")
        if "429" in str(e):
            print("  Limite de requisições. Aguardando 30s...")
            time.sleep(30)
            return buscar_gabarito(client, modelo, questao)
        return "ERRO"

    return "?"


def main():
    print("="*60)
    print("   BUSCADOR DE GABARITO v3.1")
    print("   (Prioridade Search + Vision Fallback)")
    print("="*60)

    # Entrada do arquivo
    arquivo = input("\nArquivo .docx (ou Enter para listar):\n> ").strip()

    if not arquivo:
        docx_files = [f for f in os.listdir('.') if f.endswith('.docx')]
        if docx_files:
            print("\nArquivos disponíveis:")
            for i, f in enumerate(docx_files, 1):
                print(f"  {i}. {f}")
            escolha = input("\nEscolha o número: ").strip()
            if escolha.isdigit() and 1 <= int(escolha) <= len(docx_files):
                arquivo = docx_files[int(escolha) - 1]

    if not arquivo:
        print("Nenhum arquivo selecionado.")
        return

    if not arquivo.endswith('.docx'):
        arquivo += '.docx'

    # Inicializa
    print("\nConectando ao Gemini...")
    client = inicializar_cliente()
    modelo = encontrar_modelo()
    print(f"Modelo: {modelo}")

    # Lê questões
    print(f"\nLendo: {arquivo}")
    questoes = ler_questoes_docx(arquivo)

    if not questoes:
        print("\nNenhuma questão encontrada no documento.")
        return

    print(f"\n{'='*60}")
    print(f"Total de questões encontradas: {len(questoes)}")
    print(f"{'='*60}")

    confirma = input("\nIniciar busca do gabarito? [S/n]: ").strip().lower()
    if confirma == 'n':
        return

    # Processa cada questão
    gabarito = {}
    for questao in questoes:
        num = questao['numero']
        resposta = buscar_gabarito(client, modelo, questao)
        gabarito[num] = resposta
        print(f"  -> Questão {num}: {resposta}")

        if num < len(questoes):
            time.sleep(INTERVALO_REQUISICOES)

    # Exibe resultado final
    print("\n" + "="*60)
    print("         GABARITO ENCONTRADO")
    print("="*60)

    for num in sorted(gabarito.keys()):
        print(f"  Questão {num:02d}: {gabarito[num]}")

    # Formato resumido
    print("\nResumo: " + ", ".join([f"{n}-{gabarito[n]}" for n in sorted(gabarito.keys())]))

    # Salva
    nome_base = os.path.splitext(arquivo)[0]
    arquivo_saida = f"{nome_base}_GABARITO.txt"
    with open(arquivo_saida, "w", encoding="utf-8") as f:
        f.write("GABARITO\n\n")
        for num in sorted(gabarito.keys()):
            f.write(f"Questão {num}: {gabarito[num]}\n")
        f.write(f"\nResumo: {', '.join([f'{n}-{gabarito[n]}' for n in sorted(gabarito.keys())])}\n")

    print(f"\nSalvo em: {arquivo_saida}")


if __name__ == "__main__":
    main()