# -*- coding: utf-8 -*-
"""Diagnóstico do OCR: qual Tesseract está rodando e se ele lê bem.

O mesmo PDF sai certo no Linux e com lançamentos perdidos no Windows, e a causa
está no OCR, não na leitura do app. Este módulo responde, sem depender de
ninguém rodar comandos na máquina:

- qual binário do Tesseract foi usado, em que versão, e se é o que veio
  embutido no programa ou outro instalado no computador;
- quais arquivos de idioma ele carregou (português "fast" ou "standard") e de
  onde;
- se há outros Tesseract no PATH ou um TESSDATA_PREFIX apontando para outra
  pasta;
- um autoteste: o Tesseract lê linhas no formato do extrato do hotel, escritas
  numa imagem gerada aqui, e o resultado é comparado com o texto conhecido.

Usado pela barra lateral do app e pelo ``--verificar`` do programa de desktop.
"""

from __future__ import annotations

import os
import platform
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional

# A configuração validada é a do Linux, onde os extratos de outubro fecham com o
# total de cada documento: modelo "fast" do português (tessdata_fast 4.1.0, 1,98 MB).
# O modelo "standard" tem cerca de 15 MB. Abaixo de 5 MB, é o "fast".
LIMITE_MODELO_FAST = 5 * 1024 * 1024

# Linhas no formato do extrato do hotel, com as armadilhas que o OCR do Windows já
# errou: data colada na hora, "1" e barra das datas, vírgula dos valores, letra no
# lugar de algarismo e cedilha.
LINHAS_TESTE = [
    "01/10/26 16:47 A46539 AGUA SEM GAS 2,00 5,00 10,00 0,00 0,00 10,00",
    "11/10/26 09:15 A46521 CALÇA 1,00 8,00 8,00 0,00 0,00 8,00",
    "27/10/26 14:31 A47002 MACACAO 3,00 15,00 45,00 0,00 0,00 45,00",
    "29/10/26 21:08 A47110 LAVANDERIA 1,00 100,00 100,00 0,00 0,00 100,00",
]

# Os dois autotestes: (tamanho da letra em px, fator de borrão, tom da tinta).
# "Limpo" é a letra do extrato a 300 dpi, a resolução que o app usa. "Digitalizado"
# é a mesma linha a 250 dpi, borrada e em tinta cinza, como sai de um escâner: fica
# perto do limite em que o OCR começa a errar, e por isso separa um Tesseract que lê
# bem de um que lê mal.
#
# A referência é o que a configuração validada (Linux, Tesseract 5.3.4, português
# fast) acerta em cada um, dos 42 campos. A fonte é a que vem dentro do Pillow, para
# a imagem ser a mesma em qualquer computador e a nota poder ser comparada.
TESTES = {
    "limpo (300 dpi)": {"tamanho": 38, "borrao": 1.0, "tinta": 0, "referencia": 41},
    "digitalizado (250 dpi)": {"tamanho": 30, "borrao": 3.5, "tinta": 110, "referencia": 37},
}

# Quantos campos abaixo da referência ainda contam como a mesma qualidade.
FOLGA_REFERENCIA = 2

CONFIG_APP = "--psm 6 --oem 3"
IDIOMAS_APP = "por+eng"


@dataclass
class ResultadoTeste:
    rotulo: str
    acertos: int
    total: int
    lido: str
    referencia: int = 0
    erros: List[str] = field(default_factory=list)


@dataclass
class Diagnostico:
    disponivel: bool
    versao: str = ""
    binario: str = ""
    embutido: Optional[bool] = None
    tessdata: str = ""
    tessdata_prefix_original: str = ""
    idiomas: List[str] = field(default_factory=list)
    modelo_por: str = ""
    tamanho_por: int = 0
    outros_binarios: List[str] = field(default_factory=list)
    testes: List[ResultadoTeste] = field(default_factory=list)
    erro: str = ""
    alertas: List[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.disponivel and not self.alertas

    def relatorio(self) -> str:
        """Texto simples para copiar e mandar para a T.I."""
        linhas = [
            "Diagnóstico do OCR - Extrator Apoena",
            f"Sistema: {platform.platform()}",
        ]
        if not self.disponivel:
            linhas.append(f"OCR indisponível: {self.erro}")
            return "\n".join(linhas)
        origem = {True: "embutido no programa", False: "instalado no computador",
                  None: "do sistema"}[self.embutido]
        linhas += [
            f"Tesseract: {self.versao} ({origem})",
            f"Binário: {self.binario}",
            f"Pasta de idiomas: {self.tessdata or 'padrão do Tesseract'}",
            f"TESSDATA_PREFIX do computador: {self.tessdata_prefix_original or '(vazio)'}",
            f"Idiomas: {', '.join(self.idiomas)}",
            f"Português: {self.modelo_por} ({self.tamanho_por / 1024 / 1024:.2f} MB)",
            "Outros Tesseract no PATH: "
            + (", ".join(self.outros_binarios) if self.outros_binarios else "nenhum"),
        ]
        for t in self.testes:
            linhas.append(f"Autoteste {t.rotulo}: {t.acertos}/{t.total} campos "
                          f"(referência validada: {t.referencia}/{t.total})")
            for e in t.erros[:8]:
                linhas.append(f"    {e}")
        if self.alertas:
            linhas.append("Alertas:")
            linhas += [f"  - {a}" for a in self.alertas]
        else:
            linhas.append("Sem alertas: OCR igual ao validado.")
        return "\n".join(linhas)


def _pasta_embutida() -> Optional[Path]:
    """Pasta do Tesseract que vem dentro do programa de desktop, se houver."""
    pasta = os.environ.get("EXTRATOR_TESSERACT_DIR")
    return Path(pasta) if pasta else None


def _binario_em_uso(pytesseract) -> str:
    cmd = pytesseract.pytesseract.tesseract_cmd
    if os.path.isabs(cmd):
        return cmd
    return shutil.which(cmd) or cmd


def _todos_no_path() -> List[str]:
    nome = "tesseract.exe" if os.name == "nt" else "tesseract"
    vistos, achados = set(), []
    for pasta in os.environ.get("PATH", "").split(os.pathsep):
        candidato = Path(pasta) / nome
        try:
            if candidato.is_file():
                real = str(candidato.resolve()).lower() if os.name == "nt" else str(candidato.resolve())
                if real not in vistos:
                    vistos.add(real)
                    achados.append(str(candidato))
        except OSError:
            continue
    return achados


def _achar_por(tessdata: str, binario: str) -> Optional[Path]:
    """Onde está o por.traineddata que o Tesseract vai carregar."""
    if tessdata:  # com TESSDATA_PREFIX definido, o Tesseract só olha ali
        arquivo = Path(tessdata) / "por.traineddata"
        return arquivo if arquivo.is_file() else None
    candidatos = []
    if binario:
        candidatos.append(Path(binario).parent / "tessdata")
    for base in ("/usr/share/tesseract-ocr/5/tessdata", "/usr/share/tesseract-ocr/4.00/tessdata",
                 "/usr/share/tessdata", "/usr/local/share/tessdata",
                 "/opt/homebrew/share/tessdata"):
        candidatos.append(Path(base))
    for pasta in candidatos:
        arquivo = pasta / "por.traineddata"
        if arquivo.is_file():
            return arquivo
    return None


def _fonte(tamanho: int):
    from PIL import ImageFont

    return ImageFont.load_default(size=tamanho)


def _normalizar(token: str) -> str:
    return token.strip(".,;:|'\"_-").upper()


def autoteste(pytesseract, rotulo: str, tamanho: int, borrao: float = 1.0, tinta: int = 0,
              referencia: int = 0) -> ResultadoTeste:
    """Escreve as linhas de teste numa imagem e confere campo a campo o que o OCR leu."""
    from PIL import Image, ImageDraw

    fonte = _fonte(tamanho)
    altura_linha = int(tamanho * 1.6)
    largura = max(int(fonte.getlength(l)) for l in LINHAS_TESTE) + 2 * tamanho
    img = Image.new("L", (largura, altura_linha * len(LINHAS_TESTE) + 2 * tamanho), 255)
    desenho = ImageDraw.Draw(img)
    for i, linha in enumerate(LINHAS_TESTE):
        desenho.text((tamanho, tamanho + i * altura_linha), linha, fill=tinta, font=fonte)
    if borrao > 1:
        # reduzir e ampliar de volta perde detalhe como um escâner de baixa resolução
        reduzida = img.resize((int(img.width / borrao), int(img.height / borrao)),
                              Image.BILINEAR)
        img = reduzida.resize(img.size, Image.BILINEAR)

    lido = pytesseract.image_to_string(img, lang=IDIOMAS_APP, config=CONFIG_APP)
    linhas_lidas = [l for l in lido.splitlines() if l.strip()]

    acertos, total, erros = 0, 0, []
    for i, esperada in enumerate(LINHAS_TESTE):
        obtida = linhas_lidas[i] if i < len(linhas_lidas) else ""
        tokens_obtidos = [_normalizar(t) for t in obtida.split()]
        faltando = []
        for token in esperada.split():
            total += 1
            if _normalizar(token) in tokens_obtidos:
                acertos += 1
            else:
                faltando.append(token)
        if faltando:
            erros.append(f"linha {i + 1}: esperado {' '.join(faltando)} | lido \"{obtida}\"")
    return ResultadoTeste(rotulo, acertos, total, lido, referencia, erros)


def diagnosticar(rodar_autoteste: bool = True) -> Diagnostico:
    try:
        import pytesseract
        versao = str(pytesseract.get_tesseract_version())
    except Exception as erro:  # sem binário, sem pytesseract, binário quebrado
        return Diagnostico(disponivel=False, erro=str(erro) or erro.__class__.__name__)

    d = Diagnostico(disponivel=True, versao=versao)
    d.binario = _binario_em_uso(pytesseract)
    d.tessdata = os.environ.get("TESSDATA_PREFIX", "")
    d.tessdata_prefix_original = os.environ.get("EXTRATOR_TESSDATA_PREFIX_ORIGINAL",
                                                d.tessdata)
    try:
        d.idiomas = sorted(pytesseract.get_languages())
    except Exception:
        d.idiomas = []

    embutida = _pasta_embutida()
    if embutida is not None:
        try:
            d.embutido = Path(d.binario).resolve().parent == embutida.resolve()
        except OSError:
            d.embutido = None
    else:
        d.embutido = None

    d.outros_binarios = [b for b in _todos_no_path()
                         if os.path.normcase(str(Path(b).resolve()))
                         != os.path.normcase(str(Path(d.binario).resolve()))]

    por = _achar_por(d.tessdata, d.binario)
    if por is not None:
        d.tamanho_por = por.stat().st_size
        d.modelo_por = "fast" if d.tamanho_por < LIMITE_MODELO_FAST else "standard/best"

    # ---- alertas: o que difere da configuração validada ----
    if "por" not in d.idiomas:
        d.alertas.append("Falta o idioma português: o OCR vai ler só em inglês.")
    if embutida is not None and d.embutido is False:
        d.alertas.append(f"O programa está usando um Tesseract de fora do pacote ({d.binario}).")
    if d.modelo_por and d.modelo_por != "fast":
        d.alertas.append("O português carregado não é o modelo validado (fast, 1,98 MB).")

    if rodar_autoteste:
        for rotulo, parametros in TESTES.items():
            try:
                teste = autoteste(pytesseract, rotulo, **parametros)
            except Exception as erro:
                d.alertas.append(f"Autoteste {rotulo} não rodou: {erro}")
                continue
            d.testes.append(teste)
            if teste.acertos < teste.referencia - FOLGA_REFERENCIA:
                d.alertas.append(
                    f"Autoteste {rotulo}: {teste.acertos} de {teste.total} campos, abaixo dos "
                    f"{teste.referencia} da configuração validada. Este OCR lê pior: "
                    "confira os extratos digitalizados com atenção.")
    return d


if __name__ == "__main__":
    print(diagnosticar().relatorio())
