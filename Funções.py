from tkinter import filedialog, ttk
import fitz  # PyMuPDF para manipular PDFs
import re, os, threading
import io
from pathlib import Path
from PIL import Image
import pytesseract
import win32com.client as win32 #
from pathlib import Path #
from datetime import datetime
import os
import threading

# Configuração do Tesseract (Certifique-se de ajustar o caminho para o Tesseract instalado no seu sistema)
pytesseract.pytesseract.tesseract_cmd = r"C:\Users\FWVB\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"



def Extrair_Anexos_Email(self):
    
    self.log("Extraindo os documentos encontrados no email e salvando na pasta local...\n")
    pass
    
    #Executando a função Verificar_EOU_Criar_Pasta. Essa função verifica se uma pasta existe para salvar os arquivos do email.
    def Verificar_EOU_Criar_Pasta(caminho_pasta):

        pasta = Path(caminho_pasta)
        if not pasta.exists():
            self.log(f"A pasta '{pasta}' não existe. Criando agora...")
            pasta.mkdir(parents=True, exist_ok=True)
            self.log(f"Pasta criada com sucesso no local: {pasta}\n")
        else:
            self.log(f"A pasta já existe no local.\n")
        return pasta

    destino = Verificar_EOU_Criar_Pasta(Path.cwd() / "Download de Arquivos Escaneados") 

    self.log(f"Arquivos serão armazenados nesse caminho: {destino}\n\n --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------\n")

    #Essa função conecta ao email e salva os anexos dos emails da subpasta "Escaneados"

    try:
        # Conecta ao Outlook
        outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
        self.log("Conexão com o Outlook realizada com sucesso!\n")
            # Inicializa a variável para armazenar o grupo correto
        grupo_correto = None
        for i in range(1, outlook.Folders.Count + 1):
            grupo = outlook.Folders.Item(i)
            # Verifica se o grupo não contém "Arquivo Morto" no nome
            if "Arquivo Morto" not in grupo.Name:
                grupo_correto = grupo
                self.log(f"Grupo de pastas principal encontrado: {grupo.Name}\n\n --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------\n")
                break

        # Função para encontrar a subpasta Escaneados e extrair os arquivos encontrados

        # Procura pela subpasta "Escaneados"
        subpasta_desejada = "Escaneados"
        try:
            subpasta = grupo_correto.Folders[subpasta_desejada]
            self.log(f"Subpasta encontrada: {subpasta.Name}\n")
            # Acessa os emails dentro da subpasta
            mensagens = subpasta.Items
            mensagens.Sort("[ReceivedTime]", True)  # Ordena os emails por data (mais recente primeiro)
            self.log(f"Total de itens encontrados na subpasta '{subpasta_desejada}': {len(mensagens)}\n")
            # Processa os emails da subpasta
            for m in mensagens:
                try:
                    self.log(f"------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------\n\n               - Processando email: {m.Subject} | Enviado em: {m.SentOn}\n")
                    # Salva anexos
                    if m.Attachments:
                        for att in m.Attachments:
                            try:
                                filename = att.FileName if att.FileName else "Sem_Nome_Anexo"
                                att.SaveAsFile(destino / filename)
                                self.log(f"Anexo salvo: {filename}\n")
                            except Exception as e:
                                    self.log(f"Erro ao salvar anexo: {e}\n")
                    else:
                            self.log("Nenhum anexo encontrado neste email.\n")
                except Exception as e:
                        self.log(f"Erro ao processar email: {e}\n")
                except KeyError:
                    self.log(f"Erro: Subpasta '{subpasta_desejada}' não encontrada no grupo de pastas principal.\n")
        except Exception as e:
                self.log(f"Erro ao acessar a subpasta '{subpasta_desejada}': {e}\n")
    except Exception as e:
        self.log("Erro ao conectar ao Outlook.\n")
        self.log(f"Detalhes do erro: {e}")



def Selecionar_Pasta(lbl_pasta, log):
    """
    Abre uma janela de diálogo para o usuário selecionar uma pasta.
    Atualiza a label e o log fornecidos.
    """
    pasta_selecionada = filedialog.askdirectory(title="Selecione a pasta com os arquivos PDF")

    if pasta_selecionada:
        lbl_pasta.config(text=pasta_selecionada, bootstyle="info")
        log(f"Pasta selecionada: {pasta_selecionada}")
        return pasta_selecionada
    else:
        lbl_pasta.config(text="Nenhuma pasta selecionada.", bootstyle="danger")
        log("Operação cancelada. Nenhuma pasta foi selecionada.")
        return None












































def Processar_e_RenomearTeste(self):
    """Lógica de extração de texto e renomeação dos arquivos PDF."""
    pasta = self.Pasta_Selecionada
    self.log(f"Processando arquivos na pasta: {pasta}")

    try:
        for arquivo in os.listdir(pasta):
            if arquivo.lower().endswith('.pdf'):
                caminho_completo = os.path.join(pasta, arquivo)
                self.log(f"-> Extraindo texto de: {arquivo}")

                texto = self.Extrair_textoPDF(caminho_completo)

                if texto is None:
                    self.log(f"ERRO: Não foi possível processar {arquivo}.")
                    continue

                self.log(f"Texto extraído: {texto[:150]}...")  # Log dos primeiros 150 caracteres do texto
                numeros = self.Extrair_Numeros(texto)

                if 'Ordem' in numeros and 'AR' in numeros:
                    novo_nome = f"{numeros['AR']}.pdf"
                    novo_caminho = os.path.join(pasta, novo_nome)

                    try:
                        if os.path.exists(novo_caminho) and novo_caminho != caminho_completo:
                            self.log(f"AVISO: Arquivo {novo_nome} já existe. Pulando.")
                            continue

                        os.rename(caminho_completo, novo_caminho)
                        self.log(f"-> Renomeado com sucesso para: {novo_nome}")
                    except Exception as e:
                        self.log(f"ERRO: Falha ao renomear {arquivo}: {str(e)}")
                else:
                    self.log(f"AVISO: Não foi possível encontrar os números necessários em {arquivo}")
        self.log("Processo de renomeação concluído.")
    except Exception as e:
        self.log(f"ERRO GERAL durante o processamento: {str(e)}")

def Renomear_Thread_SeparadoTesste(self):
        """Inicia a função de renomear em um thread separado."""
        if not self.Pasta_Selecionada:
            self.log("ERRO: Por favor, selecione uma pasta primeiro.")
            return
        self.log("Iniciando o processamento e renomeação de arquivos...")
        threading.Thread(target=self.Processar_e_Renomear).start()

def Renomear_Thread_Separado(log):
        """Inicia a função de renomear em um thread separado."""
        if not Selecionar_Pasta:
            log("ERRO: Por favor, selecione uma pasta primeiro.")
            return
        log("Iniciando o processamento e renomeação de arquivos...")
        threading.Thread(target=log.Processar_e_Renomear).start()        


def Processar_e_Renomear(pasta_selecionada, log, Extrair_textoPDF, Extrair_Numeros):
    """
    Lógica de extração de texto e renomeação dos arquivos PDF.
    """
    log(f"Processando arquivos na pasta: {pasta_selecionada}")

    try:
        for arquivo in os.listdir(pasta_selecionada):
            if arquivo.lower().endswith('.pdf'):
                caminho_completo = os.path.join(pasta_selecionada, arquivo)
                log(f"-> Extraindo texto de: {arquivo}")

                texto = Extrair_textoPDF(caminho_completo)

                if texto is None:
                    log(f"ERRO: Não foi possível processar {arquivo}.")
                    continue

                log(f"Texto extraído: {texto[:50]}...")  # Log dos primeiros 150 caracteres do texto
                numeros = Extrair_Numeros(texto)

                if 'Ordem' in numeros and 'AR' in numeros:
                    novo_nome = f"{numeros['AR']}.pdf"
                    novo_caminho = os.path.join(pasta_selecionada, novo_nome)

                    try:
                        if os.path.exists(novo_caminho) and novo_caminho != caminho_completo:
                            log(f"AVISO: Arquivo {novo_nome} já existe. Pulando.")
                            continue

                        os.rename(caminho_completo, novo_caminho)
                        log(f"-> Renomeado com sucesso para: {novo_nome}")
                    except Exception as e:
                        log(f"ERRO: Falha ao renomear {arquivo}: {str(e)}")
                else:
                    log(f"AVISO: Não foi possível encontrar os números necessários em {arquivo}")
        log("Processo de renomeação concluído.")
    except Exception as e:
        log(f"ERRO GERAL durante o processamento: {str(e)}")


def Extrair_textoPDF(caminho_pdf, zoom=4):
    """Extrai texto de um PDF usando OCR."""
    try:
        with fitz.open(caminho_pdf) as doc:
            matriz = fitz.Matrix(zoom, zoom)
            pix = doc[0].get_pixmap(matrix=matriz)
            img = io.BytesIO(pix.tobytes("png"))
            imagem = Image.open(img)
            # Certifique-se de que o caminho do tesseract.exe está correto
            pytesseract.pytesseract.tesseract_cmd = r"C:\Users\FWVB\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"
            texto = pytesseract.image_to_string(imagem, lang="por")
        return texto
    except Exception as e:
        return None

def Extrair_Numeros(texto):
  """Extrai números de uma string de texto."""
  numeros = {}
  ar = re.search(r'Nº\s+(\d+)', texto)
  om = re.search(r'\b(\d{9,12})\b', texto)

  if ar:
      numeros['AR'] = ar.group(1)
  if om:
      numeros['Ordem'] = om.group(1).lstrip('0')
  return numeros