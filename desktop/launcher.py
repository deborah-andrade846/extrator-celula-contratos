# -*- coding: utf-8 -*-
"""Ponto de entrada do Extrator em modo desktop.

Sobe o servidor do Streamlit em segundo plano, no próprio processo, e abre o
navegador padrão apontando para ele. Para quem usa, é um programa comum: dois
cliques e a tela aparece — sem terminal, sem instalar Python, sem internet.

O Tesseract vai embutido no pacote; aqui só o colocamos no PATH antes de o app
subir, para o pytesseract encontrá-lo sozinho.
"""

import os
import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path

PORTA_PREFERIDA = 8501


def raiz_recursos() -> Path:
    """Pasta com os arquivos empacotados (o PyInstaller a expõe em _MEIPASS)."""
    empacotado = getattr(sys, "_MEIPASS", None)
    return Path(empacotado) if empacotado else Path(__file__).resolve().parent.parent


def preparar_tesseract() -> None:
    """Faz o app usar o Tesseract embutido, e só ele, se ele veio junto.

    Não basta pôr a pasta no PATH: um TESSDATA_PREFIX definido no computador, ou
    outro Tesseract instalado pela empresa, pode trocar o OCR sem aviso — e cada
    versão erra de um jeito. Por isso o binário é fixado pelo caminho completo e a
    pasta de idiomas é sempre a do pacote. O valor que o computador tinha fica
    guardado para o diagnóstico mostrar.
    """
    pasta = raiz_recursos() / "tesseract"
    binario = pasta / ("tesseract.exe" if os.name == "nt" else "tesseract")
    if not binario.exists():
        return  # sem OCR embutido: o app degrada sozinho e avisa na tela
    os.environ["PATH"] = f"{pasta}{os.pathsep}{os.environ.get('PATH', '')}"
    os.environ["EXTRATOR_TESSERACT_DIR"] = str(pasta)
    os.environ.setdefault("EXTRATOR_TESSDATA_PREFIX_ORIGINAL",
                          os.environ.get("TESSDATA_PREFIX", ""))
    tessdata = pasta / "tessdata"
    if tessdata.is_dir():
        os.environ["TESSDATA_PREFIX"] = str(tessdata)
    try:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = str(binario)
    except Exception:
        pass  # o --verificar acusa a falta do pytesseract


def caminho_do_app() -> Path:
    """Onde está o app: dentro do pacote ou, ao rodar do código-fonte, ao lado."""
    app = raiz_recursos() / "app_web.py"
    if app.exists():
        return app
    return Path(__file__).resolve().parent.parent / "app_web.py"


def escolher_porta(inicio: int = PORTA_PREFERIDA) -> int:
    """Primeira porta livre a partir de ``inicio`` (evita conflito com outro app)."""
    for porta in range(inicio, inicio + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", porta)) != 0:
                return porta
    return inicio


def abrir_navegador(porta: int) -> None:
    """Espera o servidor responder e então abre o navegador (uma vez só)."""
    endereco = f"http://localhost:{porta}"
    limite = time.time() + 60
    while time.time() < limite:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", porta)) == 0:
                webbrowser.open(endereco)
                return
        time.sleep(0.3)


def neutralizar_httptools_incompleto() -> None:
    """Faz o servidor ignorar um ``httptools`` que está pela metade.

    O uvicorn (servidor web do Streamlit) usa o ``httptools`` sempre que ``import
    httptools`` funciona. Extrair o pacote novo por cima da pasta de uma versão
    antiga deixa para trás ``_internal\\httptools`` sem o código dentro: o import
    funciona como pasta vazia, e cada conexão do navegador morre com "module
    'httptools' has no attribute 'HttpRequestParser'" — o programa fica rodando e
    a página nunca abre. Marcando o módulo como ausente, o uvicorn usa o h11, que
    vem completo no pacote.
    """
    try:
        import httptools
        httptools.HttpRequestParser  # noqa: B018 — só confere se existe
    except ImportError:
        return  # ausente de verdade: o uvicorn já cai no h11 sozinho
    except Exception:
        sys.modules.pop("httptools", None)
        sys.modules["httptools"] = None  # faz o próximo import levantar ImportError


def verificar_pacote() -> int:
    """Modo de diagnóstico (``--verificar``): confirma que o pacote está íntegro.

    Checa as três coisas que podem quebrar sem alarde num executável empacotado:
    as bibliotecas nativas (numpy, OpenCV e afins costumam perder arquivos na
    hora de empacotar), a execução do próprio app, e o OCR embutido. As três
    falham em silêncio quando testadas só pelo servidor no ar — o Streamlit
    responde em /healthz sem sequer executar o script do app.
    """
    falhas = []
    # Antes de tudo: o app, já no teste abaixo, deve enxergar o OCR do pacote.
    preparar_tesseract()
    sys.path.insert(0, str(raiz_recursos()))

    for modulo in ("numpy", "cv2", "pandas", "pdfplumber", "pypdfium2",
                   "openpyxl", "xlsxwriter", "pytesseract", "streamlit"):
        try:
            __import__(modulo)
        except Exception as erro:
            falhas.append(f"import de {modulo}: {erro}")
    if falhas:
        for falha in falhas:
            print(f"FALHOU {falha}")
        return 1
    print("Bibliotecas: todas importam.")

    # O servidor HTTP é o que o navegador toca: um protocolo quebrado deixa o
    # /healthz e o app de pé, mas nenhuma página abre.
    neutralizar_httptools_incompleto()
    try:
        from uvicorn.protocols.http.auto import AutoHTTPProtocol
    except Exception as erro:
        print(f"FALHOU servidor HTTP: {erro}")
        return 1
    print(f"Servidor HTTP: {AutoHTTPProtocol.__name__}")

    app = caminho_do_app()
    try:
        from streamlit.testing.v1 import AppTest
        teste = AppTest.from_file(str(app), default_timeout=180).run()
        if teste.exception:
            print(f"FALHOU execução do app: {list(teste.exception)}")
            return 1
    except Exception as erro:
        print(f"FALHOU execução do app: {erro}")
        return 1
    print("App: executa sem erro.")

    import diagnostico_ocr
    diag = diagnostico_ocr.diagnosticar()
    print(diag.relatorio())
    if not diag.disponivel:
        print(f"FALHOU OCR: {diag.erro}")
        return 1
    # Falhas de montagem do pacote barram o build. O autoteste de leitura só é
    # mostrado: ele mede o Tesseract da máquina, e é o número a acompanhar.
    if "por" not in diag.idiomas:
        print(f"FALHOU OCR: falta o idioma português (encontrados: {diag.idiomas})")
        return 1
    if diag.embutido is False:
        print(f"FALHOU OCR: o pacote usou um Tesseract de fora dele ({diag.binario})")
        return 1
    if diag.modelo_por != "fast":
        print(f"FALHOU OCR: o português embutido não é o modelo validado "
              f"({diag.modelo_por or 'não encontrado'})")
        return 1
    print(f"OCR: Tesseract {diag.versao} | idiomas: {', '.join(diag.idiomas)}")
    return 0


def main() -> int:
    if "--verificar" in sys.argv:
        return verificar_pacote()

    preparar_tesseract()
    neutralizar_httptools_incompleto()
    app = caminho_do_app()
    porta = escolher_porta()
    print(f"Extrator Apoena — abrindo em http://localhost:{porta}")
    print("Feche esta janela para encerrar o programa.")
    threading.Thread(target=abrir_navegador, args=(porta,), daemon=True).start()

    sys.argv = [
        "streamlit", "run", str(app),
        f"--server.port={porta}",
        "--server.address=localhost",
        "--server.headless=true",
        "--global.developmentMode=false",
        "--browser.gatherUsageStats=false",
        "--server.maxUploadSize=500",
    ]
    from streamlit.web import cli as stcli
    return stcli.main()


if __name__ == "__main__":
    sys.exit(main())
