import fitz
import pandas as pd
import re, os, threading
from selenium import webdriver 
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from xml.sax.saxutils import escape
import time
from openpyxl import load_workbook
from selenium.common.exceptions import (
    NoSuchElementException,
    TimeoutException
)
import tkinter as tk
from tkinter import filedialog
import ttkbootstrap as ttk
import io
from PIL import Image
import pytesseract
from pynput.keyboard import Key, Controller 

import win32com.client as win32 #
from pathlib import Path #
from datetime import datetime, timedelta, timezone #
import os

# Classe principal da aplicação com a interface gráfica
class UploaderApp(ttk.Window):
    
    def __init__(self):
        super().__init__(themename="darkly") # Escolhe um tema do ttkbootstrap
        self.title("Ferramenta de Automação de Upload")
        self.geometry("908x800")

        self.pasta_selecionada = ""
        self.driver = None

        # Cria os widgets da interface
        self.create_widgets()

    def create_widgets(self):
        # Frame para os botões de controle
        control_frame = ttk.Frame(self, padding=10)
        control_frame.pack(side="top", fill="x")

         # Botão para selecionar a pasta
        btn_selecionar = ttk.Button(
            control_frame,
            text="1. Selecionar Pasta com PDFs",
            command=self.selecionar_pasta
        )
        btn_selecionar.pack(side="left", padx=5, pady=5)
        
        # Label para mostrar o caminho da pasta
        self.lbl_pasta = ttk.Label(control_frame, text="Nenhuma pasta selecionada.", bootstyle="info")
        self.lbl_pasta.pack(side="left", padx=10, pady=5)
        
        # Frame para os botões de ação
        action_frame = ttk.Frame(self, padding=10)
        action_frame.pack(side="top", fill="x")

        # Botão para processar e renomear
        btn_renomear = ttk.Button(
            action_frame,
            text="2. Processar e Renomear Arquivos",
            command=self.run_renomear_thread,
            bootstyle="primary"
        )
        btn_renomear.pack(side="left", padx=5, pady=5)
        
        # Botão para fazer upload
        btn_upload = ttk.Button(
            action_frame,
            text="3. Fazer Upload no SharePoint",
            command=self.run_upload_thread,
            bootstyle="success"
        )
        btn_upload.pack(side="left", padx=5, pady=5)

        # Frame para o log de atividades
        log_frame = ttk.Frame(self, padding=10)
        log_frame.pack(side="top", fill="both", expand=True)

        log_label = ttk.Label(log_frame, text="Log de Atividades:")
        log_label.pack(side="top", fill="x")

        self.log_text = tk.Text(log_frame, wrap="word", state="disabled")
        self.log_text.pack(side="left", fill="both", expand=True, pady=5)
        
        # Scrollbar para o log
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scrollbar.set)

    def log(self, mensagem):
        """Adiciona uma mensagem ao log de atividades da GUI."""
        self.log_text.config(state="normal")
        self.log_text.insert(tk.END, f"{time.strftime('%H:%M:%S')} - {mensagem}\n")
        self.log_text.config(state="disabled")
        self.log_text.see(tk.END) # Rola para o final do texto
    
    def fechar_janela_com_alt_f4(self):
        """
        Simula a combinação de teclas Alt + F4 para fechar a janela ativa.
        """
        keyboard = Controller()
        self.log("Enviando Alt + F4 para fechar a janela ativa...")
        keyboard.press(Key.alt)
        keyboard.press(Key.f4)
        keyboard.release(Key.f4)
        time.sleep(0.1)
        keyboard.release(Key.alt)
        self.log("Comando Alt + F4 enviado.")

    def selecionar_pasta(self):
        """Abre uma janela de diálogo para o usuário selecionar uma pasta."""
        self.pasta_selecionada = filedialog.askdirectory(title="Selecione a pasta com os arquivos PDF")
        if self.pasta_selecionada:
            self.lbl_pasta.config(text=self.pasta_selecionada, bootstyle="info")
            self.log(f"Pasta selecionada: {self.pasta_selecionada}")
        else:
            self.lbl_pasta.config(text="Nenhuma pasta selecionada.", bootstyle="danger")
            self.log("Operação cancelada. Nenhuma pasta foi selecionada.")

    def run_renomear_thread(self):
        """Inicia a função de renomear em um thread separado."""
        if not self.pasta_selecionada:
            self.log("ERRO: Por favor, selecione uma pasta primeiro.")
            return
        self.log("Iniciando o processamento e renomeação de arquivos...")
        threading.Thread(target=self.processar_e_renomear).start()

    def processar_e_renomear(self):
        """Lógica de extração de texto e renomeação dos arquivos PDF."""
        pasta = self.pasta_selecionada
        self.log(f"Processando arquivos na pasta: {pasta}")
        
        try:
            for arquivo in os.listdir(pasta):
                if arquivo.lower().endswith('.pdf'):
                    caminho_completo = os.path.join(pasta, arquivo)
                    self.log(f"-> Extraindo texto de: {arquivo}")
                    
                    texto = self.extrair_texto_pdf(caminho_completo)
                    if texto is None:
                        self.log(f"ERRO: Não foi possível processar {arquivo}.")
                        continue
                    self.log(f"Texto : {texto[:150]}...")  # Log dos primeiros 100 caracteres
                    numeros = self.extrair_numeros(texto)
                    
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

    def extrair_texto_pdf(self, caminho_pdf, zoom=4):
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

    def extrair_numeros(self, texto):
        """Extrai números de uma string de texto."""
        #if isinstance(texto, bytes):
        #    texto = texto.decode('utf-8', errors= 'replace')
        numeros = {}
        ar = re.search(r'Nº\s+(\d+)', texto)
        om = re.search(r'\b(\d{9,12})\b', texto)
        
        if ar:
            numeros['AR'] = ar.group(1)
        if om:
            numeros['Ordem'] = om.group(1).lstrip('0')
        
        return numeros

    def run_upload_thread(self):
        """Inicia a função de upload em um thread separado."""
        if not self.pasta_selecionada:
            self.log("ERRO: Por favor, selecione uma pasta primeiro.")
            return
        self.log("Iniciando o processo de upload no SharePoint...")
        threading.Thread(target=self.fazer_upload).start()

    def fazer_upload(self):
        """Lógica de automação Selenium para o upload."""
        self.log("Abrindo navegador e navegando para o SharePoint...")
        try:
            self.driver = webdriver.Firefox()
            self.driver.get("https://petrobrasbr.sharepoint.com/teams/bdoc_20250302052817/Documentos%20Compartilhados/Forms/AllItems.aspx?id=%2Fteams%2Fbdoc%5F20250302052817%2FDocumentos%20Compartilhados%2FOPERA%C3%87%C3%83O%2F1%2E2%20%2D%20CONTROLE%20DE%20AN%C3%81LISES%20DE%20RISCO&sortField=Modified&isAscending=false&viewid=747319cb%2D02f7%2D419f%2D9779%2D6f47e263099e&e=5%3Af043049b22ed4a12b70509bbbdb46ec4&sharingv2=true&fromShare=true&at=9&CT=1742210909712&OR=OWA%2DNT%2DMail&CID=ec4407e0%2Dcbb0%2Db035%2D688e%2Df8711ed903b6&clickParams=eyJYLUFwcE5hbWUiOiJNaWNyb3NvZnQgT3V0bG9vayBXZWIgQXBwIiwiWC1BcHBWZXJzaW9uIjoiMjAyNTAzMDcwMDIuMTQiLCJPUyI6IldpbmRvd3MgMTEifQ%3D%3D&cidOR=Client&FolderCTID=0x012000BF7C82D31819144AA61E9167E64BF780&useFiltersInViewXml=1")
            
            WebDriverWait(self.driver, 200).until(EC.invisibility_of_element_located((By.ID, "modalPanelIDDiv")))
            self.log("Página do SharePoint carregada.")
            
            # Chama a função de upload
            self.carregar_arquivos(self.driver, self.pasta_selecionada)
            time.sleep(1)
            self.fechar_janela_com_alt_f4()
        except Exception as e:
            self.log(f"ERRO no processo de automação: {str(e)}")
        finally:
            if self.driver:
                self.log("Feche o navegador quando terminar o upload...")
                #self.driver.quit()

    def carregar_arquivos(self, driver, pasta_arquivos):
        """Função para carregar múltiplos arquivos PDF de uma pasta."""
        self.log("Iniciando o processo de upload de arquivos...")
        
        try:
            # Encontra e clica no botão "Carregar"
            carregar_button = WebDriverWait(driver, 30).until(
                EC.element_to_be_clickable((By.XPATH, "//span[text()='Carregar']"))
            )
            carregar_button.click()
            self.log("Clicou no botão 'Carregar'.")
            
            # Encontra e clica na opção "Arquivos"
            arquivos_option = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//span[text()='Arquivos']"))
            )
            arquivos_option.click()
            self.log("Clicou na opção 'Arquivos'.")
            
            # Coleta os caminhos dos arquivos e os padroniza
            caminhos_dos_arquivos = [os.path.normpath(os.path.join(pasta_arquivos, f)) for f in os.listdir(pasta_arquivos) if f.endswith('.pdf')]
            
            if not caminhos_dos_arquivos:
                self.log("Nenhum arquivo PDF encontrado na pasta para upload.")
                return

            # Junta os caminhos em uma única string
            arquivos_para_upload = '\n'.join(caminhos_dos_arquivos)
            
            # Encontra o elemento de input de arquivo
            file_input_element = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//input[@type='file']"))
            )
            self.log("Elemento de input de arquivo encontrado.")

            self.log(f"Enviando {len(caminhos_dos_arquivos)} arquivos de uma só vez...")
            
            # Envia a string completa com todos os arquivos
            file_input_element.send_keys(arquivos_para_upload)
            self.log("Arquivos enviados com sucesso.")
            
        except TimeoutException as e:
            self.log(f"ERRO de tempo limite: {e.msg}")
        except NoSuchElementException as e:
            self.log(f"ERRO: Elemento não encontrado: {e.msg}")
        except Exception as e:
            self.log(f"Ocorreu um erro durante o upload: {str(e)}")
            
        return "Upload de todos os arquivos concluído com sucesso."

# Função principal que inicia a aplicação
if __name__ == "__main__":
    app = UploaderApp()
    app.mainloop()