import os
import time
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# Importa a função de leitura que já construímos no seu ficheiro principal
from jpg_caracter_reader import ler_imagem_e_processar, gravar_no_excel

class NovoFicheiroHandler(FileSystemEventHandler):
    def on_created(self, event):
        # 1. Verifica se o que foi criado é um ficheiro (e não uma pasta)
        if not event.is_directory:
            caminho_completo = event.src_path
            nome_ficheiro = os.path.basename(caminho_completo)
            
            # 2. Verifica se o ficheiro novo é uma imagem JPG ou PNG
            if nome_ficheiro.lower().endswith(('.jpg', '.jpeg', '.png')):
                print(f"\n📸 DETETADO: Novo ficheiro copiado -> {nome_ficheiro}")
                
                # Pequena pausa de 1 segundo para garantir que o Windows terminou de colar o ficheiro por completo
                time.sleep(1)
                
                try:
                    # 3. Executa o Scan Automático e grava na linha em branco do Excel
                    dados = ler_imagem_e_processar(nome_ficheiro)
                    gravar_no_excel(dados)
                except Exception as e:
                    print(f"❌ Erro ao processar ficheiro automático: {e}")

if __name__ == "__main__":
    # Define a pasta atual (".") como a zona de vigilância
    caminho_para_vigiar = "."
    
    event_handler = NovoFicheiroHandler()
    observer = Observer()
    observer.schedule(event_handler, path=caminho_para_vigiar, recursive=False)
    
    print(f"👀 O Python está ativo e a vigiar a pasta: '{os.path.abspath(caminho_para_vigiar)}'")
    print("Sempre que colar uma foto nova aqui, o scan será feito automaticamente! (Prima Ctrl+C para desligar)\n")
    
    observer.start()
    try:
        while True:
            time.sleep(1) # Mantém o script ativo sem gastar memória do computador
    except KeyboardInterrupt:
        observer.stop()
        print("\nVigilância desligada com sucesso.")
    observer.join()
