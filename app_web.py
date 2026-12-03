# -*- coding: utf-8 -*-
"""
Extrator de Relatórios - Apoena
Versão Unificada: Fiscal (OCR + NAI) + Hotel + Exames + Refeições
"""

import streamlit as st
import pdfplumber
import pandas as pd
import re
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pytesseract
import cv2
import numpy as np
from typing import List, Tuple, Dict, Optional
from dataclasses import dataclass, asdict
import logging
from contextlib import contextmanager
from functools import lru_cache
import gc
import unicodedata

import diagnostico_ocr

# ==================== CONFIGURAÇÕES GLOBAIS ====================
COLUNAS_CONFIG = {
    # Apartamento e Observação entram depois do Total, de propósito: as seis primeiras
    # colunas seguem sendo as de sempre, e a tabela dinâmica montada sobre elas continua
    # valendo.
    "hotel": ["Arquivo", "Data", "Informação adicional", "Qtde", "Unidade", "Total",
              "Apartamento", "Observação"],
    "exames": ["Arquivo", "Exame", "Valor"],
    "refeicoes": ["Arquivo", "Data", "Total"],
    "refeicoes_empresas": ["Arquivo", "Empresa", "Total"],
    "fiscal": [
        "Arquivo", "Tipo NAI", "Data", "Nº NF", "Chave da NF-e", "Fornecedor", 
        "UF", "NCM", "Descrição", "CFOP", "Valor NF", "BC ICMS", "ICMS", 
        "% Interna", "ICMS Origem", "VR DIFAL", "OBS"
    ]
}

# ==================== LOGGING ====================
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# ==================== DATACLASS PARA ESTATÍSTICAS ====================
@dataclass
class EstatisticasProcessamento:
    arquivo: str
    total_linhas_encontradas: int = 0
    sucesso: int = 0
    falhas: int = 0

    def taxa_sucesso(self) -> float:
        if self.total_linhas_encontradas == 0:
            return 0.0
        return (self.sucesso / self.total_linhas_encontradas) * 100

# ==================== GERENCIADOR DE MEMÓRIA ====================
@contextmanager
def gerenciar_memoria(limite_mb: int = 500):
    try:
        yield
    finally:
        gc.collect()

# ==================== FUNÇÕES AUXILIARES ====================
def _sem_acento(texto):
    return ''.join(c for c in unicodedata.normalize('NFKD', texto) if not unicodedata.combining(c))


def converter_para_numero(valor_str):
    if not valor_str or valor_str == "N/D":
        return None
    try:
        return float(valor_str.replace('.', '').replace(',', '.'))
    except:
        return valor_str

# ==================== OCR COM VISÃO COMPUTACIONAL ====================
# O OCR depende do binário do Tesseract, que é um pacote de sistema (apt) e nem sempre
# existe no ambiente — a Streamlit Cloud, por exemplo, pode falhar ao instalar pacotes apt.
# Sem ele o app continua funcionando com a camada de texto dos PDFs (o caminho mais rápido
# e preciso); só os PDFs digitalizados ficam de fora, com aviso claro na interface.
MSG_OCR_INDISPONIVEL = (
    "OCR indisponível neste ambiente (Tesseract não instalado). "
    "A leitura usa apenas a camada de texto do PDF — PDFs digitalizados (imagem) não serão lidos. "
    "Para habilitar, instale os pacotes de `apt-packages.txt`."
)

@lru_cache(maxsize=1)
def ocr_disponivel() -> bool:
    """Indica se o binário do Tesseract está instalado (resultado memorizado)."""
    try:
        pytesseract.get_tesseract_version()
        return True
    except Exception:
        logger.warning("Tesseract não encontrado: OCR desabilitado nesta execução.")
        return False

@st.cache_resource(show_spinner="Conferindo o OCR deste computador...")
def diagnostico_do_ocr() -> diagnostico_ocr.Diagnostico:
    """Diagnóstico do OCR, uma vez por execução do programa (leva cerca de 1 s)."""
    return diagnostico_ocr.diagnosticar()

def avisar_ocr_indisponivel(contexto: str = "") -> None:
    """Mostra um aviso único e legível quando o OCR foi pedido mas não há Tesseract."""
    prefixo = f"{contexto}: " if contexto else ""
    st.warning(f"⚠️ {prefixo}{MSG_OCR_INDISPONIVEL}")

# Confiança mínima do OSD para aceitar uma rotação. O Tesseract às vezes sugere
# "girar 180°" para páginas já corretas com confiança ínfima (ex.: 0.01); confiar
# nesse palpite vira uma página boa de cabeça para baixo e destrói o OCR.
OSD_CONF_MINIMA = 2.0

def corrigir_rotacao(img_cinza):
    """Detecta orientação via OSD em resolução reduzida (rápido) e corrige a imagem original.

    Só aplica a rotação quando o OSD tem confiança suficiente; caso contrário mantém
    a imagem original (que, na prática, quase sempre já está na orientação correta).
    """
    try:
        img_baixa = cv2.resize(img_cinza, None, fx=0.5, fy=0.5)
        osd = pytesseract.image_to_osd(img_baixa, output_type=pytesseract.Output.DICT)
        rotate = osd.get('rotate', 0)
        conf = float(osd.get('orientation_conf', 0) or 0)
        if rotate and conf < OSD_CONF_MINIMA:
            return img_cinza  # palpite pouco confiável: não arrisca girar
        if rotate == 90:
            return cv2.rotate(img_cinza, cv2.ROTATE_90_CLOCKWISE)
        elif rotate == 180:
            return cv2.rotate(img_cinza, cv2.ROTATE_180)
        elif rotate == 270:
            return cv2.rotate(img_cinza, cv2.ROTATE_90_COUNTERCLOCKWISE)
    except Exception:
        pass
    return img_cinza

_ROTACOES_CV = {
    90: cv2.ROTATE_90_CLOCKWISE,
    180: cv2.ROTATE_180,
    270: cv2.ROTATE_90_COUNTERCLOCKWISE,
}

def _preparar_imagem_ocr(pagina, rotacao=None, resolucao=300):
    """Rasteriza, corrige a rotação e binariza uma página para OCR de alta precisão.

    Devolve a imagem binarizada (numpy) para que os consumidores possam tanto extrair
    o texto puro quanto os dados posicionais (image_to_data) a partir da mesma base.

    Quando ``rotacao`` (0/90/180/270) é informada, aplica exatamente essa rotação; caso
    contrário decide página a página via OSD (``corrigir_rotacao``). ``resolucao`` (DPI)
    permite trocar precisão por velocidade quando o texto fino não é necessário.
    """
    img_pil = pagina.to_image(resolution=resolucao).original
    img_cv = np.array(img_pil)
    if len(img_cv.shape) == 3:
        img_cv = cv2.cvtColor(img_cv, cv2.COLOR_RGB2BGR)
    img_cinza = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
    if rotacao is None:
        img_cinza = corrigir_rotacao(img_cinza)
    elif rotacao in _ROTACOES_CV:
        img_cinza = cv2.rotate(img_cinza, _ROTACOES_CV[rotacao])
    img_suave = cv2.GaussianBlur(img_cinza, (3, 3), 0)
    _, img_bin = cv2.threshold(img_suave, 0, 255, cv2.THRESH_BINARY | cv2.THRESH_OTSU)
    return img_bin

def _detectar_rotacao_documento(pdf, amostras=5):
    """Descobre a rotação predominante do documento com uma votação de OSD.

    O OSD por página às vezes devolve confiança baixa em páginas boas (deixando-as sem
    girar e ilegíveis). Como todas as páginas do relatório têm a mesma orientação,
    amostramos as primeiras páginas, somamos a confiança de cada rotação sugerida e
    aplicamos o vencedor a todas — bem mais robusto que decidir página a página.
    """
    from collections import defaultdict
    votos = defaultdict(float)
    paginas = pdf.pages[:amostras] if len(pdf.pages) >= amostras else pdf.pages
    for pagina in paginas:
        try:
            img = cv2.cvtColor(np.array(pagina.to_image(resolution=150).original), cv2.COLOR_RGB2GRAY)
            osd = pytesseract.image_to_osd(img, output_type=pytesseract.Output.DICT)
            votos[int(osd.get('rotate', 0))] += float(osd.get('orientation_conf', 0) or 0)
        except Exception:
            pass
    return max(votos, key=votos.get) if votos else 0

def ocr_pagina(pagina, rotacao=None) -> str:
    """Aplica Visão Computacional + OCR de alta precisão numa única página do pdfplumber.

    Sem ``rotacao``, a orientação é decidida pelo OSD. Passar ``0`` lê a página como
    ela está, útil para reler quando o palpite do OSD estragou a leitura.
    """
    return pytesseract.image_to_string(_preparar_imagem_ocr(pagina, rotacao=rotacao),
                                       lang='por+eng', config='--psm 6 --oem 3')

def ler_texto_com_ocr(arquivo_pdf):
    texto_completo = ""
    barra_progresso = st.progress(0, text="A aplicar Visão Computacional e OCR...")
    with pdfplumber.open(arquivo_pdf) as pdf:
        total_paginas = len(pdf.pages)
        for i, pagina in enumerate(pdf.pages):
            texto_completo += ocr_pagina(pagina) + "\n"
            barra_progresso.progress((i + 1) / total_paginas, text=f"OCR: Página {i+1} de {total_paginas}")
    barra_progresso.empty()
    return texto_completo

# ==================== PARSER FISCAL ====================
class FiscalParser:
    PADROES = {
        '89701': re.compile(r'^(\d{2}/\d{2}/\d{4})\s+(\d+)\s+(\d{44})\s+(.*?)\s+([A-Z]{2})\s+(.*?)\s+(\d{4})\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s*$'),
        '92284': re.compile(r'^(\d{2}/\d{2}/\d{4})\s+(\d+)\s+(\d{44})\s+([A-Z]{2})\s+(\d{8})\s+(\d{4})\s+(.*?)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s*(.*?)\s*$'),
        'MISTO': re.compile(r'^(\d{2}/\d{2}/\d{4})\s+(\d+)\s+(\d{44})\s+(.*?)\s+([A-Z]{2})\s+(\d{8})\s+(.*?)\s+(\d{4})\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s*$')
    }

    @classmethod
    def parsear_linha(cls, linha: str, arquivo: str) -> Optional[Dict]:
        if not re.match(r'^\d{2}/\d{2}/\d{4}\s+\d+\s+\d{44}', linha):
            return None
        for tipo, padrao in cls.PADROES.items():
            m = padrao.match(linha)
            if m:
                return cls._montar_registro(m, tipo, arquivo)
        return None

    @staticmethod
    def _montar_registro(m, tipo, arquivo):
        if tipo == 'MISTO':
            return {
                "Arquivo": arquivo, "Tipo NAI": "Misto", "Data": m.group(1), "Nº NF": m.group(2),
                "Chave da NF-e": m.group(3), "Fornecedor": m.group(4).strip(), "UF": m.group(5),
                "NCM": m.group(6), "Descrição": m.group(7).strip(), "CFOP": m.group(8),
                "Valor NF": converter_para_numero(m.group(9)), "BC ICMS": converter_para_numero(m.group(10)),
                "ICMS": converter_para_numero(m.group(11)), "% Interna": converter_para_numero(m.group(12)),
                "ICMS Origem": converter_para_numero(m.group(13)), "VR DIFAL": converter_para_numero(m.group(14)), "OBS": ""
            }
        elif tipo == '89701':
            return {
                "Arquivo": arquivo, "Tipo NAI": "89701", "Data": m.group(1), "Nº NF": m.group(2),
                "Chave da NF-e": m.group(3), "Fornecedor": m.group(4).strip(), "UF": m.group(5),
                "NCM": "", "Descrição": m.group(6).strip(), "CFOP": m.group(7),
                "Valor NF": converter_para_numero(m.group(8)), "BC ICMS": None, "ICMS": None,
                "% Interna": None, "ICMS Origem": converter_para_numero(m.group(9)),
                "VR DIFAL": converter_para_numero(m.group(10)), "OBS": ""
            }
        else:  # 92284
            return {
                "Arquivo": arquivo, "Tipo NAI": "92284", "Data": m.group(1), "Nº NF": m.group(2),
                "Chave da NF-e": m.group(3), "Fornecedor": "", "UF": m.group(4),
                "NCM": m.group(5), "Descrição": m.group(7).strip(), "CFOP": m.group(6),
                "Valor NF": converter_para_numero(m.group(8)), "BC ICMS": converter_para_numero(m.group(9)),
                "ICMS": converter_para_numero(m.group(10)), "% Interna": converter_para_numero(m.group(11)),
                "ICMS Origem": None, "VR DIFAL": converter_para_numero(m.group(12)), "OBS": m.group(13).strip()
            }

# ==================== EXTRAÇÃO FISCAL COMPLETA ====================
def extrair_fiscal(arquivo_pdf, usar_ocr: bool):
    dados_locais, rejeitadas = [], []
    stats = EstatisticasProcessamento(arquivo=arquivo_pdf.name)

    if usar_ocr and not ocr_disponivel():
        avisar_ocr_indisponivel(arquivo_pdf.name)
        usar_ocr = False

    if usar_ocr:
        texto = ler_texto_com_ocr(arquivo_pdf)
    else:
        texto = ""
        with pdfplumber.open(arquivo_pdf) as pdf:
            for pagina in pdf.pages:
                txt = pagina.extract_text(layout=True)
                if txt:
                    texto += txt + "\n"

    linhas_brutas = texto.split('\n')
    linhas_limpas = []
    for linha in linhas_brutas:
        linha = re.sub(r'(?<!^)(?=\d{2}/\d{2}/\d{4}\s+\d+\s+\d{44})', '\n', linha)
        for sub in linha.split('\n'):
            sub = re.sub(r'[|—\[\]]', '', sub)
            sub = re.sub(r'\b([A-Z]{2})\.', r'\1', sub)
            linhas_limpas.append(sub.strip())

    for linha in linhas_limpas:
        if not linha or not re.match(r'^\d{2}/\d{2}/\d{4}\s+\d+\s+\d{44}', linha):
            continue
        stats.total_linhas_encontradas += 1
        registro = FiscalParser.parsear_linha(linha, arquivo_pdf.name)
        if registro:
            dados_locais.append(registro)
            stats.sucesso += 1
        else:
            stats.falhas += 1
            rejeitadas.append({"Arquivo": arquivo_pdf.name, "Linha Completa Não Processada": linha})

    return dados_locais, rejeitadas, stats

# ==================== EXTRAÇÃO HOTEL ====================
# Token monetário no formato brasileiro (15,00 / 1.234,56) ou lido pelo OCR com
# ponto no lugar da vírgula (15.00 / 1.234.56). São as duas casas decimais que evitam
# capturar código ou número solto da descrição, então a parte inteira não precisa ser
# limitada a três dígitos: o extrato escreve milhar sem ponto ("13103,00"), e exigir
# o separador fazia qualquer lançamento de R$ 1.000,00 para cima passar despercebido.
_TOKEN_VALOR_HOTEL = re.compile(r'^\d+(?:\.\d{3})*[.,]\d{2}$')

# O rótulo do hóspede chega do OCR com trocas típicas (Hospede, H0spede, princ1pal).
# Exigir a grafia exata fazia o nome se perder e a planilha inteira sair como
# "NÃO_IDENTIFICADO" — daí a tolerância no acento, no zero por "o" e no um por "i"/"l".
_RE_HOSPEDE = re.compile(r'h[oó0]spede\s+pr[ilí1]nc[ilí1]pal\s*[:;]?\s*(.+)', re.IGNORECASE)

def _extrair_nome_hospede(linha: str) -> Optional[str]:
    """Devolve o nome do hóspede na linha, ou None se ela não for a do rótulo."""
    achado = _RE_HOSPEDE.search(linha)
    if not achado:
        return None
    # O nome termina onde começa o próximo campo da mesma linha (CPF, Empresa...).
    nome = re.split(r'\||\bCPF\b|\bEMPRESA\b', achado.group(1), flags=re.IGNORECASE)[0]
    nome = " ".join(nome.split()).strip(" .:-")
    return nome or None


# Assunto que o nome do arquivo carrega depois do nome da pessoa. Três PDFs do mesmo
# hóspede ("FULANO DIARIAS", "FULANO CONSUMO", "FULANO LAVANDERIA") viravam três
# rótulos distintos na planilha, e a dinâmica somava a mesma pessoa em três linhas.
_RE_ASSUNTO_ARQUIVO = re.compile(
    r'[\s_-]*\b(?:'
    r'di[áa]rias?|consumos?|lavanderia|frigobar|hospedagem|extrato|'
    r'passa[\s_-]*porte(?:[\s_-]*\S+)?|passaporte(?:[\s_-]*\S+)?'
    r')\b(?:[\s_-]*(?:e|de|do|da))?',
    re.IGNORECASE,
)


def _identificacao_do_arquivo(nome_arquivo: str) -> str:
    """Nome da pessoa a partir do nome do PDF, quando o hóspede não é identificado."""
    nome = re.sub(r'\.pdf$', '', nome_arquivo, flags=re.IGNORECASE)
    nome = nome.replace('_', ' ')
    # O assunto pode vir repetido ("DIARIA E CONSUMO"): remove todas as ocorrências.
    limpo = " ".join(_RE_ASSUNTO_ARQUIVO.sub(' ', nome).split()).strip(" .-")
    # Um arquivo cujo nome é só o assunto ("CONSUMO.pdf") não perde a origem.
    return limpo or " ".join(nome.split()).strip() or nome_arquivo


def _tokens_nome(nome: str) -> List[str]:
    """Tokens comparáveis de um nome: sem acento, sem pontuação, em caixa alta."""
    return [t for t in re.split(r'[^0-9A-Za-zÀ-ÿ]+', _sem_acento(nome).upper()) if t]


# Partículas que não ajudam a distinguir uma pessoa de outra.
_PARTICULAS_NOME = {"DE", "DA", "DO", "DAS", "DOS", "E"}


def _nome_e_abreviacao(curto: str, longo: str) -> bool:
    """Diz se ``curto`` é o mesmo nome de ``longo``, escrito de forma mais curta.

    "REGINALDO B. LEITE" é "REGINALDO BATISTA LEITE"; "ARMANDO MARQUES" é "ARMANDO
    MARQUES DE MELLO FILHO". Exige que cada token do nome curto apareça, em ordem e
    como início de um token do longo, e que o primeiro token bata por inteiro — sem
    isso "DANIEL CHAVES" casaria com "DANIEL MONTEIRO MACHADO".
    """
    tokens_curto = [t for t in _tokens_nome(curto) if t not in _PARTICULAS_NOME]
    tokens_longo = [t for t in _tokens_nome(longo) if t not in _PARTICULAS_NOME]
    if not tokens_curto or len(tokens_curto) > len(tokens_longo):
        return False
    # Mesmo número de tokens ainda pode ser abreviação ("REGINALDO B. LEITE" para
    # "REGINALDO BATISTA LEITE"); aí o desempate é quem escreve mais letras.
    if len(tokens_curto) == len(tokens_longo):
        if sum(map(len, tokens_curto)) >= sum(map(len, tokens_longo)):
            return False
    if tokens_curto[0] != tokens_longo[0]:
        return False
    i = 0
    for token in tokens_curto:
        while i < len(tokens_longo) and not tokens_longo[i].startswith(token):
            i += 1
        if i == len(tokens_longo):
            return False
        i += 1
    return True


def consolidar_hospedes(dados: List[Dict]) -> List[Dict]:
    """Unifica os rótulos que são a mesma pessoa escrita de formas diferentes.

    O nome tirado do arquivo ("EDUARDO SIMOES") e o lido no extrato ("EDUARDO SIMOES
    ALBUQUERQUE") são a mesma pessoa; sem juntá-los, cada um vira uma linha da tabela
    dinâmica. O nome mais completo vence. Um rótulo curto que sirva para duas pessoas
    diferentes fica como está — melhor um nome curto do que somar quem não deve.
    """
    rotulos = {d["Arquivo"] for d in dados if d.get("Arquivo")}
    equivalente = {}
    for curto in rotulos:
        candidatos = [longo for longo in rotulos if _nome_e_abreviacao(curto, longo)]
        if len(candidatos) == 1:
            equivalente[curto] = candidatos[0]
    # "A" -> "A B" -> "A B C": segue a cadeia até o nome mais completo.
    for curto in list(equivalente):
        visto = {curto}
        destino = equivalente[curto]
        while destino in equivalente and destino not in visto:
            visto.add(destino)
            destino = equivalente[destino]
        equivalente[curto] = destino
    for d in dados:
        d["Arquivo"] = equivalente.get(d.get("Arquivo"), d.get("Arquivo"))
    return dados


# Correções pontuais de OCR nas descrições. A lista é curta e explícita de propósito:
# o Tesseract troca Ç por G, mas uma regra genérica G→Ç estragaria palavras legítimas
# ("GAS" viraria "ÇAS"). Só entram aqui trocas observadas em documentos reais.
_CORRECOES_DESCRICAO = {
    "CALGA": "CALÇA",
    "CALCA": "CALÇA",
}

# Ruído que o OCR às vezes cola no início da descrição: uma ou duas letras seguidas de
# poucos dígitos ("N14 CAMISA", "N:14 CAMISA") ou um número solto que já está nas
# colunas de quantidade e valor ("8 MEIAS", "16,50 BERMUDA", "1 AGUA SEM GAS"). Só
# remove quando ainda sobra texto depois — a descrição nunca é só o número.
_RE_RUIDO_INICIAL = re.compile(r'^(?:[A-Z]{1,2}[:.]?\d{1,3}|\d{1,3}(?:[.,]\d{1,2})?)\s+(?=\D)')

# Diária: "Apart. 058 (MST2)" e "Apart. 086 1C (LUX2) (No show)". O que interessa na
# dinâmica é o tipo do apartamento — com o número junto, cada quarto virava uma coluna
# própria e as 5 categorias de diária viravam 23. Número e ressalva vão para colunas
# separadas, então nada se perde.
_RE_DIARIA_HOTEL = re.compile(
    r'^Apart\.?\s*(?P<apartamento>.*?)\s*\(\s*(?P<tipo>[A-Z]{2,4}\d?)\s*\)\s*(?P<obs>.*)$',
    re.IGNORECASE,
)


def _corrigir_descricao(info: str) -> str:
    """Limpa ruído do OCR e corrige trocas conhecidas, preservando o resto do texto."""
    info = _RE_RUIDO_INICIAL.sub('', info.strip())
    return " ".join(_CORRECOES_DESCRICAO.get(p.upper(), p) for p in info.split())


def _separar_diaria(info: str) -> Tuple[str, str, str]:
    """Devolve (descrição, apartamento, observação) de uma linha de diária.

    Numa linha que não é diária, a descrição volta em caixa alta e as outras duas
    vazias: "jaqueta" e "JAQUETA" são o mesmo item e precisam somar juntos.
    """
    achado = _RE_DIARIA_HOTEL.match(info)
    if not achado:
        return info.upper(), "", ""
    obs = achado.group("obs").strip(" ()")
    apartamento = " ".join(_digitos_recuperados(t) for t in achado.group("apartamento").split())
    return achado.group("tipo").upper(), apartamento, obs


# Data que abre a linha de lançamento. O ano de 4 dígitos só é aceito quando começa
# por 19/20: sem essa trava, o "\d{2,4}" engolia a hora colada pelo OCR e a data saía
# como "24/08/2617" (de "24/08/26 17:23"). A alternativa de 2 dígitos vem depois, para
# que "24/08/2026" continue casando por inteiro.
_RE_DATA_HOTEL = re.compile(r'^(\d{1,2}/\d{1,2}/(?:(?:19|20)\d{2}|\d{2}))')


def _normalizar_valor_hotel(valor: str) -> float:
    """Converte o token do extrato em número, para a planilha somar sem retrabalho.

    Saía como texto ("220,00"), e texto o Excel não soma: a tabela dinâmica dava zero
    até alguém converter coluna por coluna. Aceita o formato brasileiro (1.234,56) e o
    ponto decimal que o OCR às vezes devolve (15.00).
    """
    valor = valor.strip()
    if ',' in valor:
        valor = valor.replace('.', '').replace(',', '.')
    try:
        return float(valor)
    except ValueError:
        return 0.0

# Valor cuja vírgula o OCR comeu: "1,00" vira "100" e "10,00" vira "1000". Os dois
# últimos algarismos são sempre os centavos, e é por isso que se exigem pelo menos
# três: com menos, o token seria quantidade solta ou ruído, não dinheiro.
_TOKEN_VALOR_SEM_VIRGULA = re.compile(r'^\d{3,}$')

# Letras que o OCR devolve no lugar de algarismos, pelo desenho parecido. É o que
# transforma "2,00 5,00 10,00" em "2,OO 5,OO 1O,OO" e faz a linha inteira ser
# descartada, porque nenhum desses tokens é reconhecido como dinheiro.
_LETRAS_POR_DIGITO = str.maketrans({
    "O": "0", "o": "0", "D": "0", "Q": "0",
    "I": "1", "l": "1", "i": "1", "|": "1",
    "Z": "2", "z": "2",
    "S": "5", "s": "5",
    "G": "6", "b": "6",
    "T": "7",
    "B": "8",
    "g": "9", "q": "9",
})


def _digitos_recuperados(token: str) -> str:
    """Troca por algarismo as letras que o OCR confundiu, quando o token é um número.

    Só devolve algo diferente quando sobra exclusivamente o que compõe um número, uma
    data ou uma hora: "2,OO" vira "2,00" e "OO,OO" vira "00,00", mas "BLUSA", "MST2" e
    "GAS" não viram número nenhum, e "A46539" segue sendo a comanda que é. Tokens de
    uma ou duas letras ficam de fora — "OS" virando "05" seria chute, não leitura.
    """
    if len(token) < 3 and not any(caractere.isdigit() for caractere in token):
        return token
    recuperado = token.translate(_LETRAS_POR_DIGITO)
    # A barra e os dois-pontos entram porque data e hora passam por aqui; deixar o
    # token virar número só quando sobra exclusivamente o que compõe um número, uma
    # data ou uma hora é o que preserva "A46539" e "MST2".
    return recuperado if re.fullmatch(r'[\d.,:/]+', recuperado) else token


# A linha do extrato tem seis colunas numéricas: Qtde, Unidade, Bruto, Desc., Taxas e
# Total. Parar nelas evita que a leitura siga para trás e recolha como valor um pedaço
# da descrição — a comanda que perdeu a letra ("A46521" lido "446521"), por exemplo.
_COLUNAS_NUMERICAS_HOTEL = 6


def _valores_do_fim(partes: List[str], tolerante: bool) -> Tuple[int, List[float]]:
    """Lê os números do fim da linha. Devolve onde a descrição termina e os valores."""
    valores: List[float] = []
    i = len(partes) - 1
    while i >= 0 and len(valores) < _COLUNAS_NUMERICAS_HOTEL:
        token = partes[i] if not tolerante else _digitos_recuperados(partes[i])
        if _TOKEN_VALOR_HOTEL.match(token):
            valores.insert(0, _normalizar_valor_hotel(token))
        elif tolerante and _TOKEN_VALOR_SEM_VIRGULA.match(token):
            valores.insert(0, int(token) / 100)
        else:
            break
        i -= 1
    return i, valores


def _fecha(valor: float, referencia: float, tolerancia: float = 0.01) -> bool:
    """Compara dois valores em reais, tolerando o arredondamento de centavos."""
    return abs(valor - referencia) <= tolerancia


def _quantidade_e_unitario(valores: List[float]) -> Tuple[float, float, bool]:
    """Separa Qtde e Unidade entre os números da linha, conferindo pela aritmética.

    A linha traz Qtde, Unidade, Bruto, Desc., Taxas e Total, e Qtde × Unidade tem de
    fechar com o Bruto. Quando o OCR perde a coluna Qtde, os números escorregam uma
    casa e o valor unitário vai para a quantidade: "CALÇA 2,00 8,00 16,00" lido sem o
    "2,00" virava quantidade 8 de um item de R$ 16,00. A conta desfaz o engano — o
    unitário divide o total e devolve a quantidade que o documento tinha.

    Devolve (qtde, unitário, conferido).
    """
    total = valores[-1]
    qtde, unitario = valores[0], valores[1]
    # Linha legitimamente zerada (cortesia): não há o que reconstruir.
    if total == 0 and qtde * unitario == 0:
        return qtde, unitario, True
    # Caminho normal: o produto fecha com o Bruto (ou com o Total, quando não há
    # desconto nem taxa — o caso de todo lançamento destes extratos). Uma referência
    # zerada fecha com qualquer coisa multiplicada por zero, e um fator zerado fecha
    # com ela: nenhum dos dois prova nada, e aceitá-los deixava passar a linha em que
    # o OCR perdeu Qtde e Unidade de uma vez — o Bruto caía na quantidade e a unidade
    # saía 0,00 na planilha.
    referencias = [total]
    if len(valores) >= 4:
        referencias.append(valores[2])
    if qtde > 0 and unitario > 0:
        if any(_fecha(qtde * unitario, ref) for ref in referencias if ref > 0):
            return qtde, unitario, True
    # Só a coluna Qtde se perdeu: o primeiro número é o valor unitário, e a
    # quantidade sai da divisão do total por ele. Aceita apenas inteiro plausível.
    # O segundo número precisa existir — com ele zerado não houve escorregamento de
    # uma casa e sim a perda de Qtde e Unidade juntas, e aí a linha sozinha não
    # distingue "8 meias de R$ 5,00" de "1 meia de R$ 40,00": isso fica para
    # ``reparar_quantidades``, que conhece o preço do item.
    if qtde > 0 and unitario > 0 and total > 0:
        candidata = total / qtde
        if _fecha(candidata, round(candidata)) and 1 <= round(candidata) <= 999:
            return float(round(candidata)), qtde, True
    return qtde, unitario, False


# Texto que marca a linha cuja conta não fecha, na coluna Observação.
_MARCA_CONFERIR = "Conferir quantidade"


def reparar_quantidades(dados: List[Dict]) -> List[Dict]:
    """Repõe Qtde e Unidade das linhas que a aritmética não confirmou.

    Quando o OCR perde as colunas Qtde e Unidade de uma vez, sobram Bruto, Desc.,
    Taxas e Total, e não há na própria linha como separar "8 meias de R$ 5,00" de
    "1 meia de R$ 40,00". Mas o valor unitário de cada item é o mesmo no extrato
    inteiro — AGUA SEM GAS a R$ 5,00, CALÇA a R$ 8,00 —, então as linhas que a conta
    confirmou dizem quanto custa a peça, e o total dividido por esse preço devolve a
    quantidade que o documento tinha.

    Só repõe quando o item aparece com um único preço e a divisão dá inteiro
    plausível. O que sobrar continua marcado para conferência, com os números como
    foram lidos: numa conferência de valores, um número errado calado é pior do que
    um número duvidoso apontado.
    """
    from collections import defaultdict
    precos = defaultdict(set)
    for registro in dados:
        if registro.get("_conferido") and registro["Unidade"] > 0:
            precos[registro["Informação adicional"]].add(registro["Unidade"])

    for registro in dados:
        if not registro.get("_conferido"):
            candidatos = precos.get(registro["Informação adicional"], set())
            if len(candidatos) == 1:
                unitario = next(iter(candidatos))
                qtde = registro["Total"] / unitario if unitario else 0
                if _fecha(qtde, round(qtde)) and 1 <= round(qtde) <= 999:
                    registro["Qtde"] = float(round(qtde))
                    registro["Unidade"] = unitario
                    registro["_conferido"] = True
        marcas = [m for m in registro["Observação"].split(" - ") if m and m != _MARCA_CONFERIR]
        if not registro.get("_conferido"):
            marcas.append(_MARCA_CONFERIR)
        registro["Observação"] = " - ".join(marcas)
    return dados


# O OCR lê a borda da tabela como caractere e o cola antes da data: "| 01/10/26",
# "'01/10/26", "_01/10/26". Com isso a linha não começava por data e o lançamento
# sumia sem aviso — nem a lista de linhas descartadas o mostrava, porque ela também
# procura a data no começo. Só sai pontuação: letra e algarismo ficam.
_RE_LIXO_ANTES_DA_DATA = re.compile(r'^[^0-9A-Za-zÀ-ÿ]+(?=[\dOoIlSB]{1,2}\s*/)')


def _sem_lixo_inicial(linha: str) -> str:
    """Tira a pontuação que o OCR cola antes da data no começo da linha."""
    return _RE_LIXO_ANTES_DA_DATA.sub("", linha.strip())


# O Tesseract do Windows come o espaço entre o ano e a hora: "01/10/26 16:47" chega
# como "0110/2616:47". Sem o espaço, nem a data nem a hora são reconhecidas e a linha
# inteira se perde. A hora aqui exige o separador (":", ".") para não partir um ano de
# quatro dígitos ("29/10/2026") ao meio.
_RE_HORA_COLADA_NO_ANO = re.compile(r'(?<=/\d{2})(?=\d{1,2}[:.;°]\d{2}(?:[:.]\d{2})?(?:\s|$))')


def _descolar_hora(linha: str) -> str:
    """Devolve o espaço que o OCR tirou entre o ano da data e a hora."""
    return _RE_HORA_COLADA_NO_ANO.sub(" ", linha)


# A fonte do extrato é fina e falhada justamente no "1" e na barra: o OCR lê
# "01/10/26" como "0110/26", "05/10/26" como "05Ã0/26", "27/10/26" como "27h0/26" e
# "11/10/26" como "N/0/26". O resto da linha sai perfeito — hora, descrição, comanda,
# valores —, mas sem data válida o lançamento inteiro era descartado: foi assim que
# um mês de outubro perdeu diárias e lavanderia em quase metade dos extratos. O que
# sobra legível é o ano no fim ("/26") e, quase sempre, os dois algarismos do dia.
# O que vem colado depois do ano (a hora, sem espaço: "0110/2616:47") é ignorado.
_RE_DATA_ILEGIVEL = re.compile(r'^(?P<miolo>[^/\s]{1,6}(?:/[^/\s]{1,3})?)/(?P<ano>\d{2})(?!\d)')
# O que só a linha de lançamento tem: a Comanda (consumo) ou o Apart. (diária).
_RE_MARCA_LANCAMENTO = re.compile(r'Comanda|Apart\b', re.IGNORECASE)
# A hora também sai estragada: "16:41" chega como "1641", "16.41", "16-41" ou
# "16 41". Os dois algarismos dos minutos depois de um ou dois da hora, com no
# máximo um sinal (ou espaço) entre eles, é a forma que resiste ao OCR.
_HORA_HOTEL = r'\d{1,2}(?:[:.;,°\-]|\s)?\d{2}'
_RE_HORA_HOTEL = re.compile(rf'^{_HORA_HOTEL}(?:\s|$)')


def _data_ilegivel(linha: str) -> Optional[Dict]:
    """Reconhece a linha de lançamento cuja data o OCR estragou além do conserto.

    Exige o que só uma linha de lançamento tem: um token terminado em "/AA" seguido da
    hora. Devolve o ano e o dia que deu para ler (ou None), e a data em si é decidida
    depois, com o documento inteiro à vista — ver ``_resolver_datas_ilegiveis``.
    """
    tokens = linha.split()
    # A hora não entra na planilha: serve só de sinal de que a linha é um lançamento.
    # Quando ela some ou sai ilegível, a Comanda ou o Apart. dão o mesmo sinal.
    if len(tokens) < 3 or not (_RE_HORA_HOTEL.match(" ".join(tokens[1:]))
                               or _RE_MARCA_LANCAMENTO.search(linha)):
        return None
    achado = _RE_DATA_ILEGIVEL.match(tokens[0])
    if not achado:
        return None
    # Dois "1" finos lado a lado viram "N": "11/10/26" chega como "N/0/26" ou "NÃo/26".
    miolo = achado.group("miolo")
    miolo = "11" + miolo[1:] if miolo.startswith("N") else miolo
    inicio = miolo[:2].translate(_LETRAS_POR_DIGITO)
    dia = int(inicio) if inicio.isdigit() and 1 <= int(inicio) <= 31 else None
    return {"lido": tokens[0], "ano": achado.group("ano"), "dia": dia}


# Marca, na coluna Observação, o Total que o OCR leu errado e a conta da linha refez.
_MARCA_TOTAL_CORRIGIDO = "Total refeito pela conta da linha"


def _total_pela_conta(valores: List[float]) -> float:
    """O Total da linha, refeito pela conta quando o OCR o leu errado.

    O OCR troca o "8" por "3" com frequência: "CAMISETA 1,00 8,00 8,00 0,00 0,00 3,00"
    entrava na planilha com R$ 3,00, e a linha nem aparecia como perdida — ela foi
    aproveitada, só que com o valor errado. A própria linha tem como provar o engano:
    Qtde × Unidade e o Bruto são duas leituras independentes; quando concordam entre
    si, Bruto − Desc. + Taxas é o Total, e o número lido no fim é que está errado.
    Só vale com as seis colunas lidas — com menos, não há duas testemunhas.
    """
    if len(valores) != _COLUNAS_NUMERICAS_HOTEL:
        return valores[-1]
    qtde, unitario, bruto, desconto, taxas, total = valores
    pela_conta = bruto - desconto + taxas
    # Total igual ao Bruto é leitura confirmada: aí quem errou foi Desc. ou Taxas
    # ("0,00" lido "9,00"), e refazer a conta com eles estragaria um Total certo.
    if (bruto > 0 and _fecha(qtde * unitario, bruto) and not _fecha(total, bruto)
            and not _fecha(pela_conta, total)):
        return round(pela_conta, 2)
    return total


def limpar_linha_hotel(linha, nome_hospede):
    linha = _descolar_hora(_sem_lixo_inicial(linha))
    # 1. A linha precisa começar por uma data. O dia/mês podem vir com 1 dígito
    #    porque o OCR às vezes perde um algarismo (ex.: lê "1/06/26" em vez de
    #    "11/06/26"); sem isso a linha seria descartada.
    match = _RE_DATA_HOTEL.match(linha)
    if not match:
        # Data e hora também chegam com letra no lugar do algarismo ("O1/1O/26 O6:O9"),
        # e aí a linha inteira era descartada antes mesmo de alguém olhar os valores.
        cabeca = linha.split(" ")
        linha = " ".join([_digitos_recuperados(t) for t in cabeca[:2]] + cabeca[2:])
        match = _RE_DATA_HOTEL.match(linha)
    data_incerta = None
    if not match:
        data_incerta = _data_ilegivel(linha)
        if data_incerta is None:
            return None
    if match:
        data = match.group(1)
        resto = linha[match.end():].strip()
    else:
        data = ""
        resto = linha.split(" ", 1)[1].strip()
    # 2. Remove um horário opcional logo após a data. Aceita HH:MM / HH:MM:SS e
    #    também formas em que o OCR perdeu o separador ou trocou por ponto
    #    (ex.: "1412", "0915", "10.11").
    resto, hora_lida = re.subn(rf'^{_HORA_HOTEL}(?::\d{{2}})?(?=\s|$)\s*', '', resto)
    partes = resto.split()
    # A hora não vai para a planilha: ilegível ("1x:4z"), ela só sujaria a descrição.
    if not hora_lida and partes and ":" in partes[0] and len(partes[0]) <= 6:
        partes, hora_lida = partes[1:], 1
    # 3. Coleta os tokens numéricos finais (Qtde Unidade Bruto Desc. Taxas Total).
    #    O OCR às vezes come a vírgula e devolve "100" no lugar de "1,00". Quando isso
    #    acontece com a linha toda, nenhum número é reconhecido e o lançamento some da
    #    planilha; quando acontece com um só, ele sobra na descrição. A leitura
    #    tolerante só prevalece se render mais números E a conta deles fechar — um
    #    palpite que não fecha não entra.
    i, valores = _valores_do_fim(partes, tolerante=False)
    i_tolerante, valores_tolerantes = _valores_do_fim(partes, tolerante=True)
    if (len(valores_tolerantes) > len(valores) and len(valores_tolerantes) >= 3
            and _quantidade_e_unitario(valores_tolerantes)[2]):
        i, valores = i_tolerante, valores_tolerantes
    # Precisa ao menos de Qtde, Unidade e Total para ser uma linha de consumo/diária
    if len(valores) < 3:
        return None
    # 4. Monta a informação adicional (tudo antes dos números) e captura a Comanda
    info_completa = " ".join(partes[:i + 1]).replace("|", "-").strip()
    # A comanda é capturada inteira, letras no meio inclusive: lida como "A4GS39" pelo
    # OCR, o padrão antigo guardava só o "A4" e duas comandas diferentes viravam a
    # mesma chave — bastava isso para a correção de datas uniformizar o que não devia.
    m_comanda = re.search(r'Comanda\s+([A-Za-z0-9]+)', info_completa, re.IGNORECASE)
    comanda = m_comanda.group(1).upper() if m_comanda else None
    info = re.split(r'\s*-\s*Comanda', info_completa, flags=re.IGNORECASE)[0].strip()
    info = _corrigir_descricao(info)
    descricao, apartamento, observacao = _separar_diaria(info)
    total = _total_pela_conta(valores)
    if total != valores[-1]:
        observacao = " - ".join(filter(None, [observacao, _MARCA_TOTAL_CORRIGIDO]))
        valores = valores[:-1] + [total]
    qtde, unitario, conferido = _quantidade_e_unitario(valores)
    return {
        "Arquivo": nome_hospede,
        "Data": data,
        "Informação adicional": descricao,
        "Qtde": qtde,
        "Unidade": unitario,
        "Total": valores[-1],
        "Apartamento": apartamento,
        "Observação": observacao,
        "_comanda": comanda,
        "_info": info,
        "_sem_hora": not hora_lida,
        "_conferido": conferido,
        "_data_incerta": data_incerta,
    }

# Marca, na coluna Observação, a data que foi deduzida sem confirmação.
_MARCA_CONFERIR_DATA = "Conferir data"


def _como_data(texto: str):
    """"dd/mm/aa" (ou dd/mm/aaaa) como date, ou None se não for uma data válida."""
    from datetime import datetime
    for formato in ("%d/%m/%y", "%d/%m/%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def _resolver_datas_ilegiveis(dados: List[Dict], texto: str = "") -> List[Dict]:
    """Dá data aos lançamentos cuja data o OCR não deixou ler.

    O extrato carrega a resposta em volta da linha: os itens da mesma Comanda têm a
    mesma data; as linhas vêm em ordem cronológica; e o mês é o do extrato. Por ordem
    de confiança: a data da Comanda; o dia lido no mês do extrato, se cabe entre as
    linhas vizinhas; a data das vizinhas quando elas concordam (ou o dia do meio,
    numa sequência de diárias). O que só sair por palpite fica marcado para conferir.
    """
    from collections import Counter
    from datetime import date, timedelta
    certas = [(i, _como_data(d["Data"])) for i, d in enumerate(dados) if not d.get("_data_incerta")]
    certas = [(i, dt) for i, dt in certas if dt]
    if not any(d.get("_data_incerta") for d in dados):
        return dados
    meses = Counter((dt.month, dt.year) for _, dt in certas)
    if not meses:
        # Extrato de uma linha só, e é ela que perdeu a data: o mês vem do cabeçalho
        # (entrada, saída e emissão do extrato), que fica numa fonte mais legível.
        cabecalho = (_como_data(t) for t in re.findall(r'\b\d{2}/\d{2}/\d{2}(?:\d{2})?\b', texto))
        meses = Counter((dt.month, dt.year) for dt in cabecalho if dt)
    por_comanda = {}
    for i, dt in certas:
        if dados[i].get("_comanda"):
            por_comanda.setdefault(dados[i]["_comanda"], Counter())[dt] += 1

    for i, registro in enumerate(dados):
        incerta = registro.get("_data_incerta")
        if not incerta:
            continue
        anterior = next((dt for j, dt in reversed(certas) if j < i), None)
        seguinte = next((dt for j, dt in certas if j > i), None)
        palpite = None
        if incerta["dia"] and meses:
            mes, ano = meses.most_common(1)[0][0]
            try:
                palpite = date(ano, mes, incerta["dia"])
            except ValueError:
                palpite = None
        cabe = palpite and (anterior is None or anterior <= palpite) and (seguinte is None or palpite <= seguinte)

        escolhida, segura = None, True
        if registro.get("_comanda") in por_comanda:
            escolhida = por_comanda[registro["_comanda"]].most_common(1)[0][0]
        elif cabe:
            escolhida = palpite
        elif anterior and seguinte and anterior == seguinte:
            escolhida = anterior
        elif anterior and seguinte and (seguinte - anterior).days == 2:
            escolhida = anterior + timedelta(days=1)
        else:
            escolhida, segura = palpite or anterior or seguinte, False

        if escolhida:
            registro["Data"] = escolhida.strftime("%d/%m/%y")
        else:
            registro["Data"] = incerta["lido"]
            segura = False
        if not segura:
            registro["Observação"] = " - ".join(filter(None, [registro["Observação"], _MARCA_CONFERIR_DATA]))
    return dados


def _corrigir_datas_por_comanda(dados):
    """Corrige datas quebradas pelo OCR usando a Comanda como âncora.

    Todos os itens de uma mesma Comanda pertencem ao mesmo lançamento (mesma data).
    Quando o OCR perde um dígito do dia (ex.: "1/06/26" em vez de "11/06/26"),
    adotamos a data predominante da Comanda, preferindo o formato com dia/mês de
    2 dígitos em caso de empate.
    """
    from collections import defaultdict
    grupos = defaultdict(list)
    for d in dados:
        if d.get("_comanda"):
            grupos[d["_comanda"]].append(d)
    canonica = re.compile(r'^\d{2}/\d{2}/\d{2,4}$')
    for linhas in grupos.values():
        datas = [l["Data"] for l in linhas]
        melhor = max(datas, key=lambda dt: (datas.count(dt), 1 if canonica.match(dt) else 0))
        for l in linhas:
            l["Data"] = melhor
    _descolar_hora_da_descricao(grupos)
    return dados


# A hora mal lida entra na descrição como um token curto: "11:18" virou "NIB" em
# "NIB PECAS INTIMA". Mais que isso já é palavra, não hora.
_LIMITE_TOKEN_HORA = 5


def _descolar_hora_da_descricao(grupos):
    """Tira da descrição o token que era a hora e o OCR não soube ler.

    Toda linha do extrato traz hora depois da data. Quando as outras linhas da mesma
    Comanda tiveram a hora reconhecida e esta não, o primeiro token da descrição é
    essa hora ilegível — e sem isso "PECAS INTIMA" virava "NIB PECAS INTIMA", uma
    categoria a mais na planilha. Só age com a Comanda como testemunha: numa linha
    solta, o token fica onde está.
    """
    for linhas in grupos.values():
        if not any(not l["_sem_hora"] for l in linhas):
            continue
        for linha in linhas:
            if not linha["_sem_hora"]:
                continue
            tokens = linha["_info"].split()
            if len(tokens) < 2 or len(tokens[0]) > _LIMITE_TOKEN_HORA:
                continue
            info = " ".join(tokens[1:])
            linha["_info"] = info
            linha["Informação adicional"], linha["Apartamento"], observacao = _separar_diaria(info)
            if observacao:
                linha["Observação"] = " - ".join(filter(None, [observacao, linha["Observação"]]))


# Identificador da estadia no cabeçalho ("Global: #18377-51498"). É o que diz que dois
# PDFs falam da mesma hospedagem, mesmo tendo nomes de arquivo diferentes.
_RE_RESERVA_HOTEL = re.compile(r'Global\s*[:;]?\s*#?\s*([\w-]+)', re.IGNORECASE)


def _reserva_do_texto(texto: str) -> str:
    """Número da reserva no extrato, ou '' quando o cabeçalho não traz."""
    achado = _RE_RESERVA_HOTEL.search(texto)
    return achado.group(1) if achado else ""


# O extrato fecha com "Sub-total": a soma de diárias e consumos, exatamente a conta
# que a extração faz. É o gabarito que o próprio documento carrega.
_RE_SUBTOTAL_HOTEL = re.compile(r'Sub\s*[-–—]?\s*total\s*(\d+(?:\.\d{3})*,\d{2})', re.IGNORECASE)


def _em_reais(valor: float) -> str:
    """Formata um valor no padrão brasileiro: R$ 13.103,00."""
    return "R$ " + f"{valor:,.2f}".translate(str.maketrans(",.", ".,"))


def _sem_cifrao_de_formula(texto: str) -> str:
    """Escapa o cifrão para o Streamlit não ler o trecho como fórmula matemática.

    O markdown do Streamlit trata "$...$" como LaTeX, então "R$ 15,00 e foram
    extraídos R$ 5,00" aparecia na tela como "R 15,00 e foram extraídos R" em fonte de
    fórmula, comendo os cifrões e o espaçamento no meio do aviso.
    """
    return texto.replace("$", r"\$")


def _total_do_documento(texto: str) -> Optional[float]:
    """Valor do "Sub-total" do extrato, ou None quando a leitura não o encontrou."""
    achado = _RE_SUBTOTAL_HOTEL.search(texto)
    return _normalizar_valor_hotel(achado.group(1)) if achado else None


def _totais_declarados(texto: str) -> List[float]:
    """Todos os totais que o extrato declara: o Sub-total e as linhas "Total BRL".

    O mesmo "1" fino que some das datas some dos totais: "1100,00" já foi lido como
    "100,00" no Sub-total, e o aviso acusava R$ 1.000,00 de diferença num extrato que
    fechava. A linha "Total BRL" da tabela repete o valor (Bruto e Total), e basta uma
    das leituras bater para o documento estar conferido.
    """
    totais = [t for t in [_total_do_documento(texto)] if t is not None]
    for linha in texto.split("\n"):
        if re.match(r'\s*Total\s+BRL\b', linha, re.IGNORECASE):
            valores = _valores_do_fim(linha.split(), tolerante=False)[1]
            if len(valores) >= 2:
                totais.extend([valores[0], valores[-1]])
    return totais


def _conferir_com_o_documento(dados: List[Dict], texto: str, arquivo: str) -> None:
    """Compara o que foi extraído com o total que o próprio extrato declara.

    Uma linha que o OCR leu mal não vira erro: ela simplesmente não casa o padrão e
    some, e a planilha fica com um valor a menos sem nada avisando — foi assim que um
    lançamento de água se perdeu num extrato de dois. O documento traz a resposta no
    rodapé, então a conta é conferida contra ela e a diferença aparece na tela.
    """
    esperado = _total_do_documento(texto)
    if esperado is None:
        return
    extraido = sum(registro["Total"] for registro in dados)
    if any(_fecha(extraido, total) for total in _totais_declarados(texto)):
        return
    aviso = (
        f"⚠️ {arquivo}: o extrato fecha em {_em_reais(esperado)} e foram extraídos "
        f"{_em_reais(extraido)} — diferença de {_em_reais(abs(esperado - extraido))}. "
        "Confira o documento: alguma linha pode não ter sido lida."
    )
    perdidas = _linhas_nao_aproveitadas(texto)
    if perdidas:
        # Mostrar o que a leitura descartou transforma "falta dinheiro" em "falta esta
        # linha, lida assim" — é com isso que o defeito do OCR vira conserto.
        aviso += "\n\nLinhas com cara de lançamento que não viraram lançamento:\n" + "\n".join(
            f"- `{linha}`" for linha in perdidas
        )
    st.warning(_sem_cifrao_de_formula(aviso))
    # Quando nem a lista acima explica a diferença, o texto que o OCR devolveu é o que
    # resta para achar o defeito. Só as linhas com valor em reais: ficam de fora CPF,
    # endereço e telefone do cabeçalho, e o trecho pode ser enviado a quem for consertar.
    linhas_com_valor = [linha for linha in dict.fromkeys(texto.split("\n"))
                        if re.search(r'\d[.,]\d{2}(?:\s|$)', linha)]
    if linhas_com_valor:
        with st.expander(f"Ver o texto que a leitura obteve de {arquivo}"):
            st.code("\n".join(linhas_com_valor), language=None)


# Quantas linhas descartadas mostrar: o suficiente para reconhecer o padrão do erro,
# sem transformar o aviso num despejo de texto.
_MAX_LINHAS_PERDIDAS = 5

# Crédito e pagamento também abrem com data, mas ficam de fora da extração de
# propósito — são a contrapartida do faturamento, e listá-los como linha perdida
# mandaria o usuário procurar defeito onde não há. O sinal é o valor negativo.
_RE_VALOR_NEGATIVO = re.compile(r'-\s?\d+[.,]\d{2}')


def _linhas_nao_aproveitadas(texto: str) -> List[str]:
    """Linhas que parecem lançamento (começam por data) e a leitura não aproveitou."""
    perdidas = []
    partes = [parte
              for linha in dict.fromkeys(texto.split("\n"))
              if not any(palavra in linha for palavra in _CABECALHOS_HOTEL)
              for parte in _separar_lancamentos_grudados(linha.strip())]
    for linha in dict.fromkeys(partes):
        if limpar_linha_hotel(linha, "") is not None:
            continue
        # Começar por data é o sinal de lançamento; mas quando o OCR estragou a data
        # além do conserto, a linha ainda se denuncia pelos números do fim (Qtde,
        # Unidade, ..., Total). Sem isso ela some e o aviso fica sem pista nenhuma.
        # A hora separa o lançamento dos quadros de resumo ("Total BRL", "Frigobar
        # APT"), que também terminam em números mas nunca trazem hora.
        parece_lancamento = (
            _RE_DATA_HOTEL.match(_sem_lixo_inicial(linha))
            or (len(_valores_do_fim(linha.split(), tolerante=False)[1]) >= 3
                and (re.search(r'(?:^|\s)\d{1,2}:\d{2}(?:\s|$)', linha)
                     or re.search(r'Comanda|Apart', linha, re.IGNORECASE)))
        )
        if not parece_lancamento:
            continue
        if any(palavra in linha for palavra in _CABECALHOS_HOTEL):
            continue
        if _RE_VALOR_NEGATIVO.search(linha):
            continue
        perdidas.append(linha)
        if len(perdidas) == _MAX_LINHAS_PERDIDAS:
            break
    return perdidas


def _chave_lancamento(registro: Dict) -> tuple:
    """O que identifica um lançamento dentro de uma estadia."""
    return (
        registro.get("_comanda") or "",
        registro["Data"],
        registro["Informação adicional"],
        registro.get("Apartamento", ""),
        registro["Qtde"],
        registro["Unidade"],
        registro["Total"],
    )


def remover_lancamentos_repetidos(dados: List[Dict]) -> Tuple[List[Dict], int]:
    """Tira o mesmo lançamento contado duas vezes por dois PDFs da mesma estadia.

    O extrato de diárias costuma vir com os consumos junto, e o de consumos repete
    exatamente esses lançamentos: processar os dois arquivos cobrava o consumo duas
    vezes. Só descarta o que se repete **entre arquivos diferentes** da mesma reserva —
    dentro de um arquivo, duas linhas iguais são dois lançamentos de verdade (duas
    águas no mesmo dia, em comandas diferentes), e todas ficam.

    Devolve os dados sem as repetições e quantas linhas saíram.
    """
    from collections import defaultdict
    por_reserva = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
    for indice, registro in enumerate(dados):
        # Sem o número da reserva no cabeçalho, o hóspede serve de agrupador: a comanda
        # não se repete entre estadias, nem a diária de um mesmo dia e apartamento.
        reserva = registro.get("_reserva") or registro.get("Arquivo") or ""
        por_reserva[reserva][_chave_lancamento(registro)][registro.get("_origem")].append(indice)

    manter = set()
    for chaves in por_reserva.values():
        for por_origem in chaves.values():
            # Vale o arquivo que trouxe essa linha mais vezes; empate fica com o
            # primeiro processado.
            manter.update(max(por_origem.values(), key=len))

    resultado = [registro for indice, registro in enumerate(dados) if indice in manter]
    for registro in resultado:
        for interno in ("_comanda", "_reserva", "_origem", "_info", "_sem_hora", "_conferido",
                        "_data_incerta"):
            registro.pop(interno, None)
    return resultado, len(dados) - len(resultado)

# Linhas do cabeçalho do extrato que nunca são lançamento.
_CABECALHOS_HOTEL = ["PLAZA HOTEL", "Apartamento:", "Fechado", "Pagamentos", "Tarifário:"]


# Começo de um lançamento no meio da linha: data (inteira ou estragada, ver
# _RE_DATA_ILEGIVEL) seguida da hora. Só serve para cortar, não para ler.
_RE_INICIO_LANCAMENTO = re.compile(
    rf'\s(?=(?:\d{{1,2}}/\d{{1,2}}/\d{{2,4}}|\S{{1,6}}/\d{{2}})\s+\d{{1,2}}(?:[:.;,°\-]|\s)?\d{{2}}\s)')


def _separar_lancamentos_grudados(linha: str) -> List[str]:
    """Divide a linha em que o OCR juntou dois lançamentos.

    Com as linhas da tabela muito próximas, o Tesseract às vezes lê duas como uma:
    "19/10/26 15:41 AGUA ... 10,00 20/10/26 09:26 AGUA ... 10,00". A leitura pega os
    números do fim, aproveita o segundo lançamento e o primeiro some sem aviso —
    nem aparece como linha descartada, porque a linha foi aproveitada. Uma segunda
    data seguida de hora no meio da linha é o começo de outro lançamento.
    """
    linha = _descolar_hora(linha)
    return [parte.strip() for parte in _RE_INICIO_LANCAMENTO.split(linha) if parte.strip()]


def _lancamentos_do_texto(texto, identificacao):
    """Lê um bloco de texto (direto ou de OCR) e devolve (lançamentos, hóspede)."""
    registros = []
    nome_hospede = None
    for linha in texto.split('\n'):
        nome_na_linha = _extrair_nome_hospede(linha)
        if nome_na_linha:
            nome_hospede = nome_na_linha
            continue
        if any(palavra in linha for palavra in _CABECALHOS_HOTEL):
            continue
        for parte in _separar_lancamentos_grudados(linha):
            linha_extraida = limpar_linha_hotel(parte, nome_hospede or identificacao)
            if linha_extraida:
                registros.append(linha_extraida)
    return registros, nome_hospede


def extrair_hotel(arquivo_pdf, usar_ocr=False):
    dados = []
    # Sem hóspede identificado, a linha ainda precisa dizer de qual PDF veio: com
    # dezenas de arquivos numa rodada, "NÃO_IDENTIFICADO" deixava a planilha sem origem.
    identificacao = _identificacao_do_arquivo(arquivo_pdf.name)
    nome_hospede = None
    with pdfplumber.open(arquivo_pdf) as pdf:
        # 1. Tenta texto direto (rápido)
        paginas_texto = [pagina.extract_text() or "" for pagina in pdf.pages]
        texto_completo = "\n".join(paginas_texto)

        # 2. Aplica OCR de alta precisão se solicitado ou se o texto direto for insuficiente
        #    (PDF escaneado / sem camada de texto legível)
        texto_direto_suficiente = "Hóspede principal:" in texto_completo and texto_completo.strip() != ""
        rodar_ocr = usar_ocr or not texto_direto_suficiente
        if rodar_ocr and not ocr_disponivel():
            avisar_ocr_indisponivel(arquivo_pdf.name)
            rodar_ocr = False

        total_paginas = len(pdf.pages)
        barra = None
        if rodar_ocr:
            st.info(f"Aplicando OCR de alta precisão em {arquivo_pdf.name}...")
            barra = st.progress(0, text="OCR nas diárias...")

        # 3. Página a página, fica a leitura que rendeu mais lançamentos. O OCR de uma
        #    página com fonte problemática já perdeu o extrato inteiro de uma diária:
        #    substituir o texto direto por ele custava as linhas que só a camada de
        #    texto tinha. Em empate vale o texto direto, que não inventa caracteres.
        texto_ocr = ""
        for i, pagina in enumerate(pdf.pages):
            registros, nome = _lancamentos_do_texto(paginas_texto[i], identificacao)
            if rodar_ocr:
                texto_pagina_ocr = ocr_pagina(pagina)
                registros_ocr, nome_ocr = _lancamentos_do_texto(texto_pagina_ocr, identificacao)
                if not registros_ocr:
                    # O OSD às vezes manda girar 180° uma página que já está de pé, e
                    # então o OCR devolve o extrato inteiro ao contrário ("Total BRL"
                    # vira "mada IejoL") e nada é reconhecido. Antes de desistir da
                    # página, relê na orientação em que ela veio.
                    texto_original = ocr_pagina(pagina, rotacao=0)
                    registros_original, nome_original = _lancamentos_do_texto(texto_original, identificacao)
                    if registros_original:
                        texto_pagina_ocr = texto_original
                        registros_ocr, nome_ocr = registros_original, nome_original
                texto_ocr += texto_pagina_ocr + "\n"
                if len(registros_ocr) > len(registros):
                    registros = registros_ocr
                nome = nome or nome_ocr
                barra.progress((i + 1) / total_paginas, text=f"OCR: Página {i+1} de {total_paginas}")
            nome_hospede = nome_hospede or nome
            dados.extend(registros)

        if barra is not None:
            barra.empty()

    # O rótulo do hóspede aparece no cabeçalho, mas se só for reconhecido depois de
    # algumas linhas, elas ficariam com a identificação de reserva: uniformiza no fim.
    if nome_hospede:
        for linha_dados in dados:
            linha_dados["Arquivo"] = nome_hospede
    # Guarda de que estadia e de que arquivo veio cada linha, para reconhecer depois o
    # lançamento que dois PDFs da mesma hospedagem trazem repetido.
    reserva = _reserva_do_texto(texto_completo) or _reserva_do_texto(texto_ocr)
    for linha_dados in dados:
        linha_dados["_reserva"] = reserva
        linha_dados["_origem"] = arquivo_pdf.name
    dados = reparar_quantidades(_corrigir_datas_por_comanda(
        _resolver_datas_ilegiveis(dados, "\n".join([texto_completo, texto_ocr]))))
    # A conferência é por arquivo, antes de juntar a rodada: cada extrato declara o
    # seu próprio total, e é com ele que o que saiu dali tem de fechar.
    _conferir_com_o_documento(dados, "\n".join([texto_completo, texto_ocr]), arquivo_pdf.name)
    return dados

# ==================== EXTRAÇÃO EXAMES ====================
def extrair_exames(arquivo_pdf):
    dados = []
    with pdfplumber.open(arquivo_pdf) as pdf:
        texto_completo = "\n".join([pagina.extract_text() or "" for pagina in pdf.pages])
        linhas = texto_completo.split('\n')
        for linha in linhas:
            if "R$" in linha:
                partes = linha.split("R$")
                if len(partes) >= 2:
                    nome_exame = partes[0].replace('"', '').replace(',', '').strip()
                    valor_raw = partes[1].replace('"', '').strip()
                    try:
                        valor_limpo = valor_raw.replace('.', '').replace(',', '.')
                        valor_num = float(valor_limpo)
                        valor_formatado = f"R$ {valor_num:,.2f}".replace('.', ',')
                    except:
                        valor_formatado = f"R$ {valor_raw}"
                    
                    if nome_exame:
                        dados.append({
                            "Arquivo": arquivo_pdf.name,
                            "Exame": nome_exame,
                            "Valor": valor_formatado
                        })
    return dados

# ==================== EXTRAÇÃO REFEIÇÕES (ROBUSTA COM OCR) ====================
def extrair_refeicoes(arquivo_pdf, usar_ocr=False):
    dados = []
    data_refeicao = "DATA_NAO_ENCONTRADA"
    total_refeicoes = "TOTAL_NAO_ENCONTRADO"
    
    # 1. Tenta texto direto — lê só a primeira página (data/período) e a última (Total Geral)
    texto_primeira = ""
    texto_ultima = ""
    texto_direto_suficiente = False
    with pdfplumber.open(arquivo_pdf) as pdf:
        txt_primeira = pdf.pages[0].extract_text()
        if txt_primeira:
            texto_primeira = txt_primeira
        txt_ultima = pdf.pages[-1].extract_text()
        if txt_ultima:
            texto_ultima = txt_ultima

    texto_completo = texto_primeira + "\n" + texto_ultima

    if re.search(r'per[ií]odo', texto_primeira, re.IGNORECASE) and re.search(r'total\s*geral', texto_ultima, re.IGNORECASE):
        texto_direto_suficiente = True

    # 2. Se necessário, aplica OCR apenas nas páginas relevantes (primeira e última)
    if (usar_ocr or not texto_direto_suficiente) and not ocr_disponivel():
        avisar_ocr_indisponivel(arquivo_pdf.name)
    elif usar_ocr or not texto_direto_suficiente:
        st.info(f"Aplicando OCR em {arquivo_pdf.name}...")
        with pdfplumber.open(arquivo_pdf) as pdf:
            indices = list({0, len(pdf.pages) - 1})  # primeira e última (evita duplicar se for 1 página)
            texto_completo = ""
            barra = st.progress(0, text="OCR nas páginas relevantes...")
            for j, idx in enumerate(indices):
                texto_completo += ocr_pagina(pdf.pages[idx]) + "\n"
                barra.progress((j + 1) / len(indices), text=f"OCR: página {idx + 1}")
            barra.empty()
    
    # ---- DEBUG (opcional) ----
    # st.text_area("Texto bruto do OCR", texto_completo[:3000], height=200)
    
    # Limpeza de ruídos comuns de OCR
    texto_limpo = texto_completo.replace('|', '').replace('—', '-').replace('_', '')
    linhas = texto_limpo.split('\n')
    
    # Padrões flexíveis
    data_pattern = r'(\d{2}[/.-]\d{2}[/.-]\d{2,4})'
    # Aceita tanto números com decimais (1.234,56) quanto inteiros simples (436)
    valor_pattern = r'(\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{2})|\d+)'
    
    for i, linha in enumerate(linhas):
        # Procura "Período" (com ou sem acento)
        if re.search(r'per[ií]odo', linha, re.IGNORECASE):
            match_data = re.search(data_pattern, linha)
            if match_data:
                data_refeicao = match_data.group(1).replace('-', '/')
            elif i+1 < len(linhas):
                match_data = re.search(data_pattern, linhas[i+1])
                if match_data:
                    data_refeicao = match_data.group(1).replace('-', '/')
        
        # Procura "Total Geral"
        if re.search(r'total\s*geral', linha, re.IGNORECASE):
            match_valor = re.search(valor_pattern, linha)
            if match_valor:
                total_refeicoes = match_valor.group(1).replace('.', ',').lstrip('0')  # ajusta formato
            else:
                for offset in range(1, 3):
                    if i+offset < len(linhas):
                        match_valor = re.search(valor_pattern, linhas[i+offset])
                        if match_valor:
                            total_refeicoes = match_valor.group(1).replace('.', ',').lstrip('0')
                            break
    
    # Fallback: se não encontrou data, tenta a primeira data do documento
    if data_refeicao == "DATA_NAO_ENCONTRADA":
        match_data = re.search(data_pattern, texto_limpo)
        if match_data:
            data_refeicao = match_data.group(1).replace('-', '/')
    
    # Se encontrou algo, cria o registro
    if data_refeicao != "DATA_NAO_ENCONTRADA" or total_refeicoes != "TOTAL_NAO_ENCONTRADO":
        dados.append({
            "Arquivo": arquivo_pdf.name,
            "Data": data_refeicao,
            "Total": total_refeicoes
        })
    
    return dados

# ==================== REFEIÇÕES: TOTAL POR EMPRESA ====================
# No Mapa Gerencial de Refeições as linhas são hierárquicas e são identificadas pelo
# recuo (indentação) horizontal: as categorias de vínculo (Matriculado/Visitante/
# Contratado) ficam mais à esquerda, seguidas das EMPRESAS, depois os setores e, por
# fim, as pessoas. Medimos o recuo como fração da largura da página para ficar
# independente da resolução; a faixa abaixo isola justamente o nível das empresas.
_RECUO_EMPRESA_MIN = 0.028
_RECUO_EMPRESA_MAX = 0.043
# A coluna de quantidade fica alinhada à direita da página; só tratamos como total os
# números que aparecem a partir deste recuo.
_RECUO_COLUNA_QTDE_MIN = 0.18
# Nomes de empresa com mais tokens do que isto são, na prática, ruído de OCR.
_MAX_TOKENS_EMPRESA = 8

# Trechos de rodapé/cabeçalho que às vezes escorregam para a faixa das empresas.
_LIXO_KEYWORDS = (
    'copia', 'licenciada', 'n.p.j', 'cnpj', 'foracesso',
    'gerencial de refeicoes', 'periodo:', 'pagina', 'usuario', 'relatorio de mapa',
)

def _linha_de_rodape(texto):
    """True para linhas de rodapé/cabeçalho (não são empresas)."""
    t = _sem_acento(texto).lower()
    return any(k in t for k in _LIXO_KEYWORDS)

def _token_lixo(token):
    """Token que deve ser removido do fim de um nome de empresa.

    Nomes de empresa vêm em CAIXA ALTA; um token com minúscula só é aceito se for uma
    palavra em Título com pelo menos 4 letras (ex.: 'Total', 'Vigilância'). O restante
    (fragmentos minúsculos, símbolos soltos) é ruído de OCR.
    """
    if re.fullmatch(r'[A-ZÀ-Ý][a-zà-ÿç]{3,}', token):
        return False
    if re.search(r'[a-zà-ÿ]', token):
        return True
    if re.search(r'[^0-9A-ZÀ-ÝÇ&/.\-]', token):
        return True
    return False

def _nome_empresa_plausivel(nome):
    if re.search(r'\b0*\d{3,5}\b', nome):        # centro de custo (00002, 00017, ...)
        return True
    if re.search(r'[A-ZÀ-ÝÇ]{4,}', nome):        # palavra MAIÚSCULA com 4+ letras
        return True
    fortes = re.findall(r'[A-ZÀ-Ý][a-zà-ÿç]{2,}', nome)
    return len(fortes) >= 2                        # ex.: 'Total Vigilância'

def _limpar_nome_empresa(texto):
    """Normaliza o texto de uma linha de empresa e rejeita ruído de OCR (devolve '')."""
    tokens = texto.split()
    while tokens and _token_lixo(tokens[-1]):
        tokens.pop()
    nome = re.sub(r'\s+', ' ', ' '.join(tokens)).strip()
    if not nome:
        return ''
    # Um nome real só usa letras/dígitos e & / - . — qualquer outro símbolo é ruído.
    if re.search(r'[^0-9A-Za-zÀ-ÿ&/.\- ]', nome):
        return ''
    # Caixa errática dentro de um token (ex.: 'SEgESS') é assinatura de OCR embaralhado.
    if re.search(r'[a-zà-ÿ][A-ZÀ-Ý]', nome):
        return ''
    if len(nome.split()) > _MAX_TOKENS_EMPRESA:
        return ''
    if not _nome_empresa_plausivel(nome):
        return ''
    return nome

def _e_continuacao_de_nome(token):
    """Fragmento em CAIXA ALTA que continua um nome quebrado em duas linhas (ex.: PIQUE)."""
    return bool(re.fullmatch(r'[A-ZÀ-ÝÇ]{3,}\.?', token))

def _montar_rotulos(linhas):
    """Recebe grupos de palavras {chave: [(left, top, texto), ...]} e devolve rótulos
    (topo, recuo_em_px, texto) ordenados de cima para baixo. O ``recuo_em_px`` deve ser
    dividido pela largura da página pelo chamador para virar fração."""
    rotulos = []
    for palavras in linhas.values():
        palavras = sorted(palavras)
        rotulos.append((min(p[1] for p in palavras), palavras[0][0], ' '.join(p[2] for p in palavras)))
    rotulos.sort()
    return rotulos

def _rotulos_numeros_texto(pagina, tolerancia_linha):
    """Extrai rótulos e números direto da camada de texto do PDF (nativo, sem OCR)."""
    from collections import defaultdict
    largura = pagina.width
    numeros = []
    linhas = defaultdict(list)
    for w in pagina.extract_words():
        texto = w['text'].strip()
        if not texto:
            continue
        if re.fullmatch(r'\d{1,5}', texto) and (w['x0'] / largura) >= _RECUO_COLUNA_QTDE_MIN:
            numeros.append((w['top'], int(texto)))
            continue
        # Agrupa por linha usando a proximidade vertical (mesma faixa de "topo").
        linhas[round(w['top'] / tolerancia_linha)].append((w['x0'], w['top'], texto))
    rotulos = [(topo, left / largura, texto) for topo, left, texto in _montar_rotulos(linhas)]
    return rotulos, numeros

def _rotulos_numeros_ocr(img_bin):
    """Extrai rótulos e números de uma página digitalizada via OCR posicional."""
    from collections import defaultdict
    largura = img_bin.shape[1]
    dados = pytesseract.image_to_data(
        img_bin, lang='por+eng', config='--psm 6 --oem 3',
        output_type=pytesseract.Output.DICT
    )
    numeros = []
    linhas = defaultdict(list)  # (bloco, par, linha) -> [(left, top, texto)]
    for i in range(len(dados['text'])):
        texto = dados['text'][i].strip()
        if not texto:
            continue
        if re.fullmatch(r'\d{1,5}', texto) and (dados['left'][i] / largura) >= _RECUO_COLUNA_QTDE_MIN:
            numeros.append((dados['top'][i], int(texto)))
            continue
        chave = (dados['block_num'][i], dados['par_num'][i], dados['line_num'][i])
        linhas[chave].append((dados['left'][i], dados['top'][i], texto))
    rotulos = [(topo, left / largura, texto) for topo, left, texto in _montar_rotulos(linhas)]
    return rotulos, numeros

def _coletar_empresas_da_pagina(rotulos, numeros, tolerancia_linha, ocorrencias):
    """Percorre os rótulos de uma página, isola os que estão na faixa de recuo das
    empresas e associa o total da mesma linha, acumulando em ``ocorrencias`` (mutado)."""
    ultimo_topo = None  # topo da última empresa registrada nesta página
    for topo, recuo, texto in rotulos:
        if not (_RECUO_EMPRESA_MIN <= recuo < _RECUO_EMPRESA_MAX):
            continue
        if _linha_de_rodape(texto):
            continue
        candidatos = sorted(
            (n for n in numeros if abs(n[0] - topo) < tolerancia_linha),
            key=lambda n: abs(n[0] - topo)
        )
        total = candidatos[0][1] if candidatos else None
        if total is None:
            # Linha na faixa de empresa mas sem número: só a tratamos como continuação
            # de um nome quebrado se for um fragmento curto em CAIXA ALTA logo abaixo da
            # empresa anterior (evita engolir rodapé/ruído).
            fragmento = texto.split()
            if (ocorrencias and ultimo_topo is not None
                    and 0 < topo - ultimo_topo < tolerancia_linha * 8
                    and len(fragmento) <= 2
                    and all(_e_continuacao_de_nome(f) for f in fragmento)):
                ocorrencias[-1][0] += ' ' + ' '.join(fragmento)
                ultimo_topo = topo
            continue
        ocorrencias.append([texto, total])
        ultimo_topo = topo

def extrair_refeicoes_por_empresa(arquivo_pdf, usar_ocr=False):
    """Extrai o total de refeições agrupado por empresa.

    Identifica as empresas pelo recuo horizontal (o nível intermediário da hierarquia
    do relatório) e associa a cada uma o total já impresso na coluna de quantidade.

    Funciona com os dois formatos do relatório:
      * PDF nativo (com camada de texto): lê as palavras e suas posições diretamente,
        sem OCR — mais rápido e sem ruído;
      * PDF digitalizado (imagem): cai para OCR posicional, detectando a rotação uma
        única vez por documento (evita páginas ilegíveis por OSD de baixa confiança).

    A camada de texto é sempre preferida quando existe (é mais rápida e precisa que o
    OCR mesmo em "Alta Precisão"); o OCR só entra em PDFs digitalizados ou como fallback
    quando a leitura direta não encontra empresas. Por isso ``usar_ocr`` não força mais
    o OCR sobre um PDF que já tem texto — evita 30 s de OCR por arquivo à toa.
    """
    from collections import OrderedDict
    ocorrencias = []  # [[texto_bruto, total], ...] na ordem em que aparecem

    with pdfplumber.open(arquivo_pdf) as pdf:
        amostra = pdf.pages[0].extract_text() or ''
        tem_camada_texto = len(amostra) > 200 and re.search(r'refei|per[ií]odo', amostra, re.IGNORECASE)

        if tem_camada_texto:
            for pagina in pdf.pages:
                tolerancia_linha = 0.012 * pagina.height
                rotulos, numeros = _rotulos_numeros_texto(pagina, tolerancia_linha)
                _coletar_empresas_da_pagina(rotulos, numeros, tolerancia_linha, ocorrencias)

        # OCR quando: sem camada de texto ou a leitura direta não rendeu empresa (fallback).
        if not ocorrencias and not ocr_disponivel():
            avisar_ocr_indisponivel(arquivo_pdf.name)
        elif not ocorrencias:
            rotacao = _detectar_rotacao_documento(pdf)
            total_paginas = len(pdf.pages)
            barra = st.progress(0, text="Lendo empresas do mapa de refeições...")
            for idx, pagina in enumerate(pdf.pages):
                img_bin = _preparar_imagem_ocr(pagina, rotacao=rotacao, resolucao=200)
                tolerancia_linha = 0.012 * img_bin.shape[0]
                rotulos, numeros = _rotulos_numeros_ocr(img_bin)
                _coletar_empresas_da_pagina(rotulos, numeros, tolerancia_linha, ocorrencias)
                barra.progress((idx + 1) / total_paginas,
                               text=f"Empresas: página {idx + 1} de {total_paginas}")
            barra.empty()

    # Limpa os nomes e agrega por empresa (uma mesma empresa pode aparecer em mais de
    # uma categoria de vínculo, ex.: Matriculado e Visitante), preservando a ordem.
    totais = OrderedDict()
    for texto, total in ocorrencias:
        if total is None:
            continue
        nome = _limpar_nome_empresa(texto)
        if not nome:
            continue
        totais[nome] = totais.get(nome, 0) + total

    return [
        {"Arquivo": arquivo_pdf.name, "Empresa": nome, "Total": total}
        for nome, total in totais.items()
    ]

# ==================== EXPORTAÇÃO EXCEL ====================
def gerar_excel_formatado(df_principal, df_erros, tipo_relatorio, modo_abas):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_style = {
        "font": Font(name="Arial", size=10, bold=True, color="FFFFFF"),
        "fill": PatternFill(start_color="002060", end_color="002060", fill_type="solid"),
        "alignment": Alignment(horizontal="center")
    }

    def adicionar_aba(ws, df, nome):
        ws.title = re.sub(r'[\\/*?:\[\]]', '', nome)[:31]
        ws.append(list(df.columns))
        for cell in ws[1]:
            cell.font = header_style["font"]
            cell.fill = header_style["fill"]
            cell.alignment = header_style["alignment"]
        for r_idx, row in enumerate(df.itertuples(index=False), 2):
            ws.append(list(row))
            for cell in ws[r_idx]:
                cell.font = Font(name="Arial", size=10)
                # Quantidade e valor saem como número; o formato só escolhe como
                # aparecem, sem devolvê-los a texto.
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
        ws.freeze_panes = "A2"

    if modo_abas == "unica" or df_principal.empty:
        adicionar_aba(wb.create_sheet("Extração"), df_principal, "Extração Completa")
    else:
        for arquivo in df_principal['Arquivo'].unique():
            adicionar_aba(wb.create_sheet(), df_principal[df_principal['Arquivo'] == arquivo], arquivo[:30])

    if not df_erros.empty:
        ws_err = wb.create_sheet("⚠️ Linhas Rejeitadas")
        ws_err.append(["Arquivo", "Linha"])
        for cell in ws_err[1]:
            cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
        for row in df_erros.itertuples(index=False):
            ws_err.append(list(row))

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ==================== INTERFACE STREAMLIT ====================
st.set_page_config(page_title="Apoena Extrator", layout="wide")

st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #1A2B5E 0%, #F4614D 100%);
        padding: 1rem;
        border-radius: 10px;
        margin-bottom: 2rem;
    }
    .stat-card {
        background: #F5F7FA;
        padding: 1rem;
        border-radius: 8px;
        border-left: 4px solid #F4614D;
        margin: 0.5rem 0;
    }
    .success-badge {
        background: #22C55E;
        color: white;
        padding: 0.2rem 0.8rem;
        border-radius: 20px;
        display: inline-block;
    }
</style>
""", unsafe_allow_html=True)

col1, col2, col3 = st.columns([1, 5, 1])
with col2:
    st.markdown('<div class="main-header">', unsafe_allow_html=True)
    st.title("🚀 Extrator Universal de Dados - Apoena")
    st.caption("""
        <span style="color:#F4614D;">●</span> Processamento Inteligente 
        <span style="color:#0D9488;">●</span> OCR de Alta Precisão 
        <span style="color:#F59E0B;">●</span> 100% Local e Seguro
    """, unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 📊 Estatísticas da Sessão")
    if 'total_processados' not in st.session_state:
        st.session_state.total_processados = 0
        st.session_state.total_linhas = 0
    # Espaços reservados: a barra lateral é desenhada antes do processamento, então
    # sem isso os totais só apareceriam na interação seguinte — e ficavam zerados
    # justamente na tela em que o usuário acabou de processar os PDFs.
    _espaco_pdfs, _espaco_linhas = st.empty(), st.empty()

    def atualizar_estatisticas() -> None:
        _espaco_pdfs.metric("📄 PDFs Processados", st.session_state.total_processados)
        _espaco_linhas.metric("📋 Linhas Extraídas", st.session_state.total_linhas)

    atualizar_estatisticas()
    st.markdown("---")

    # O mesmo PDF sai certo num computador e com lançamentos perdidos em outro quando
    # o Tesseract é outro. O diagnóstico mostra qual está rodando e mede a leitura,
    # sem depender de ninguém abrir um terminal.
    if ocr_disponivel():
        _diag = diagnostico_do_ocr()
        with st.expander("🩺 Diagnóstico do OCR", expanded=bool(_diag.alertas)):
            if _diag.alertas:
                for _alerta in _diag.alertas:
                    st.warning(_alerta)
            else:
                st.success("OCR igual ao validado.")
            st.caption(f"Tesseract {_diag.versao} · português {_diag.modelo_por or '?'}")
            for _teste in _diag.testes:
                st.caption(f"Autoteste {_teste.rotulo}: {_teste.acertos}/{_teste.total} campos "
                           f"(referência {_teste.referencia})")
            st.download_button("📄 Baixar relatório para a T.I.", _diag.relatorio(),
                               file_name="diagnostico_ocr.txt", mime="text/plain")

tipo = st.radio("1. Tipo de relatório:", 
                options=["fiscal", "hotel", "exames", "refeicoes"],
                format_func=lambda x: {
                    "fiscal": "Notas Fiscais (NAI 89701/92284/Misto)",
                    "hotel": "Diárias e Consumo (Plaza Hotel)",
                    "exames": "Exames Ocupacionais (Biomed)",
                    "refeicoes": "Mapa de Refeições"
                }[x])

sub_refeicoes = "geral"
if tipo == "refeicoes":
    sub_refeicoes = st.radio(
        "1b. Detalhamento do mapa de refeições:",
        options=["geral", "empresa"],
        format_func=lambda x: "Total geral (por arquivo)" if x == "geral" else "Total por empresa",
        help="'Total por empresa' lê todas as páginas e soma as refeições de cada empresa "
             "(linhas com recuo à esquerda na hierarquia do relatório)."
    )

modo_abas = st.radio("2. Organização do Excel:", ["unica", "separadas"],
                     format_func=lambda x: "Uma única aba" if x == "unica" else "Uma aba por arquivo")

usar_ocr = False
if tipo in ["fiscal", "refeicoes", "hotel"]:
    if ocr_disponivel():
        usar_ocr = st.checkbox("🔍 OCR Alta Precisão (recomendado para PDFs escaneados ou com falhas)")
        if diagnostico_do_ocr().alertas:
            st.warning("⚠️ O OCR deste computador está diferente do validado: confira os "
                       "extratos digitalizados com atenção. Detalhes em 🩺 Diagnóstico do OCR, "
                       "na barra lateral.")
    else:
        st.checkbox("🔍 OCR Alta Precisão (indisponível neste ambiente)",
                    value=False, disabled=True, help=MSG_OCR_INDISPONIVEL)
        st.info(f"ℹ️ {MSG_OCR_INDISPONIVEL}")

arquivos = st.file_uploader("3. Selecione os PDFs:", type=['pdf'], accept_multiple_files=True)

if st.button("🚀 Extrair Dados", type="primary"):
    if not arquivos:
        st.warning("⚠️ Selecione pelo menos um arquivo PDF.")
    else:
        dados_totais = []
        rejeitados_totais = []
        stats_lista = []

        with st.spinner("Processando..."):
            for arquivo in arquivos:
                with gerenciar_memoria():
                    if tipo == "fiscal":
                        dados, rejeitados, stats = extrair_fiscal(arquivo, usar_ocr)
                        dados_totais.extend(dados)
                        rejeitados_totais.extend(rejeitados)
                        stats_lista.append(stats)
                        if stats.falhas == 0:
                            st.success(f"✅ {arquivo.name}: {stats.sucesso} linhas fiscais extraídas.")
                        else:
                            st.warning(f"⚠️ {arquivo.name}: {stats.sucesso} OK, {stats.falhas} falhas.")
                    
                    elif tipo == "hotel":
                        dados = extrair_hotel(arquivo, usar_ocr)
                        dados_totais.extend(dados)
                        if dados:
                            st.success(f"✅ {arquivo.name}: {len(dados)} itens de hotel extraídos.")
                        else:
                            st.warning(f"⚠️ {arquivo.name}: 0 itens extraídos — confira se o PDF tem consumo/diárias ou ative o OCR.")
                        stats_lista.append(EstatisticasProcessamento(arquivo=arquivo.name, sucesso=len(dados)))

                    elif tipo == "exames":
                        dados = extrair_exames(arquivo)
                        dados_totais.extend(dados)
                        if dados:
                            st.success(f"✅ {arquivo.name}: {len(dados)} exames extraídos.")
                        else:
                            st.warning(f"⚠️ {arquivo.name}: 0 exames extraídos.")
                        stats_lista.append(EstatisticasProcessamento(arquivo=arquivo.name, sucesso=len(dados)))

                    elif tipo == "refeicoes":
                        if sub_refeicoes == "empresa":
                            dados = extrair_refeicoes_por_empresa(arquivo, usar_ocr)
                            rotulo_item = "empresas"
                        else:
                            dados = extrair_refeicoes(arquivo, usar_ocr)
                            rotulo_item = "registros de refeição"
                        dados_totais.extend(dados)
                        if dados:
                            st.success(f"✅ {arquivo.name}: {len(dados)} {rotulo_item} extraídos.")
                        else:
                            st.warning(f"⚠️ {arquivo.name}: 0 {rotulo_item} extraídos — confira o PDF ou ative o OCR.")
                        stats_lista.append(EstatisticasProcessamento(arquivo=arquivo.name, sucesso=len(dados)))

        st.session_state.total_processados += len(arquivos)
        st.session_state.total_linhas += len(dados_totais)
        atualizar_estatisticas()

        if stats_lista:
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("📄 Arquivos processados", len(arquivos))
            with col2:
                st.metric("📋 Linhas extraídas", len(dados_totais))
            with col3:
                total_encontradas = sum(s.total_linhas_encontradas for s in stats_lista)
                total_sucesso = sum(s.sucesso for s in stats_lista)
                if total_encontradas > 0:
                    # Fiscal: usa linhas encontradas vs processadas com sucesso
                    taxa = total_sucesso / total_encontradas * 100
                else:
                    # Hotel, exames, refeições: usa arquivos com dados vs total de arquivos
                    arquivos_com_dados = sum(1 for s in stats_lista if s.sucesso > 0)
                    taxa = arquivos_com_dados / max(1, len(stats_lista)) * 100
                st.metric("✅ Taxa de sucesso", f"{taxa:.1f}%")

            # Destaca os arquivos que saíram com zero registros (culpados pela taxa < 100%)
            arquivos_zerados = [s.arquivo for s in stats_lista if s.sucesso == 0]
            if arquivos_zerados:
                st.error(
                    f"❌ {len(arquivos_zerados)} arquivo(s) sem nenhum dado extraído:\n\n"
                    + "\n".join(f"- {nome}" for nome in arquivos_zerados)
                    + "\n\nAbra esses PDFs para conferir se realmente têm dados; se tiverem, "
                      "tente marcar o OCR de Alta Precisão."
                )

        # Quando o mapa de refeições é detalhado por empresa, o layout de saída muda.
        tipo_saida = "refeicoes_empresas" if (tipo == "refeicoes" and sub_refeicoes == "empresa") else tipo

        # O mesmo hóspede costuma chegar em vários PDFs ("FULANO DIARIAS", "FULANO
        # CONSUMO"), e só dá para unificá-lo depois de ler todos.
        if tipo == "hotel" and dados_totais:
            # O preço de cada item é o mesmo em todos os extratos, então a rodada
            # inteira ajuda a repor o que um documento sozinho não explicava.
            dados_totais = reparar_quantidades(dados_totais)
            dados_totais, repetidos = remover_lancamentos_repetidos(dados_totais)
            if repetidos:
                st.info(
                    f"ℹ️ {repetidos} lançamento(s) apareciam em mais de um PDF da mesma "
                    "reserva (o extrato de diárias costuma repetir os consumos) e foram "
                    "contados uma vez só."
                )
            dados_totais = consolidar_hospedes(dados_totais)

        if dados_totais:
            df = pd.DataFrame(dados_totais, columns=COLUNAS_CONFIG[tipo_saida])
            df_erros = pd.DataFrame(rejeitados_totais) if rejeitados_totais else pd.DataFrame()
            excel_buffer = gerar_excel_formatado(df, df_erros, tipo_saida, modo_abas)
            with st.expander(f"👁 Prévia dos dados ({min(5, len(df))} primeiras linhas)", expanded=True):
                st.dataframe(df.head(5), use_container_width=True)
            st.download_button(
                label="📥 Baixar Excel",
                data=excel_buffer,
                file_name=f"Extracao_{tipo_saida}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.info("ℹ️ Nenhum dado foi encontrado nos arquivos enviados para o tipo selecionado.")
