import time
import os
import pandas as pd
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from dotenv import load_dotenv

# Carrega as variáveis do arquivo .env
load_dotenv()

# Lê os caminhos das pastas definidos no .env
PASTA = os.getenv("FTP_PASTA")
PASTA_RELATORIOS = os.getenv("PASTA_RELATORIOS")

class MonitorArquivos(FileSystemEventHandler):
    def on_created(self, event):
        # Pega só o nome do arquivo sem o caminho completo
        nome = os.path.basename(event.src_path)

        # Ignora arquivos temporários do Excel (começam com ~$)
        # e processa só arquivos .xlsx reais
        if event.src_path.endswith(".xlsx") and not nome.startswith("~$"):
            print(f"Arquivo novo detectado: {event.src_path}")
            processar(event.src_path)

def processar(caminho):
    # Aguarda 2 segundos para garantir que o arquivo
    # terminou de ser transferido pelo FTP
    time.sleep(2)

    # Lê o arquivo XLSX usando o engine openpyxl
    df = pd.read_excel(caminho, engine="openpyxl")
    print(df.head())

    # Pega só o nome do arquivo sem o caminho
    nome_arquivo = os.path.basename(caminho)

    # Monta o caminho completo do relatório na pasta de saída
    destino = os.path.join(
        PASTA_RELATORIOS,
        nome_arquivo.replace(".xlsx", "_relatorio.xlsx")
    )

    # Salva o relatório na pasta de relatórios
    df.to_excel(destino, index=False)
    print(f"Relatório gerado em: {destino}")

# Cria o observer que fica monitorando a pasta
observer = Observer()

# Define qual pasta monitorar e qual classe tratar os eventos
# recursive=False — não entra em subpastas
observer.schedule(MonitorArquivos(), path=PASTA, recursive=False)

# Inicia o monitoramento em background
observer.start()

print(f"Monitorando pasta: {PASTA}")

try:
    # Mantém o programa rodando indefinidamente
    # a cada 1 segundo verifica se há eventos novos
    while True:
        time.sleep(1)
except KeyboardInterrupt:
    # Quando apertar Ctrl+C para o observer
    observer.stop()

# Aguarda o observer terminar completamente antes de encerrar
observer.join()