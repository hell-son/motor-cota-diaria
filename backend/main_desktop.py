import sys
import os
import multiprocessing
import uvicorn
import webbrowser
import threading
import time

def abrir_navegador():
    """Abre o navegador padrão automaticamente após a subida do servidor."""
    time.sleep(1.2)
    webbrowser.open("http://127.0.0.1:8000")

if __name__ == "__main__":
    # Necessário para execução estável com PyInstaller no Windows
    multiprocessing.freeze_support()
    
    # Dispara a abertura da aba no navegador em thread separada
    threading.Thread(target=abrir_navegador, daemon=True).start()
    
    # Inicia o servidor FastAPI local
    from backend.app import app
    print("=" * 60)
    print(" MOTOR COTA DIARIA — SERVIDOR LOCAL ATIVO")
    print(" Acesse no navegador: http://127.0.0.1:8000")
    print(" Para encerrar, feche esta janela.")
    print("=" * 60)
    uvicorn.run(app, host="127.0.0.1", port=8000, log_level="warning")
