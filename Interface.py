import ttkbootstrap as ttk  # Interface gráfica
import tkinter as tk
from tkinter import filedialog
import time

from Funções import Extrair_Anexos_Email
from Funções import Selecionar_Pasta    
from Funções import Renomear_Thread_Separado,Extrair_Numeros,Extrair_textoPDF,Processar_e_Renomear

  
class UploaderApp(ttk.Window):
    
    def __init__(self):
        super().__init__(themename="darkly")  # Inicializa a interface
        self.title("Ferramenta de Extração e Renomeação de PDFs")
        self.geometry("1500x800")

        self.pasta_selecionada = ""

        # Cria os widgets da interface
        self.create_widgets()

    def create_widgets(self):
        # Frame para os botões de controle
        control_frame = ttk.Frame(self, padding=10)
        control_frame.pack(side="top", fill="x")

        btn_extrair = ttk.Button(
            control_frame,
            text="1. Salvar Anexos do Email",
            command=lambda: Extrair_Anexos_Email(self) 
        )
        btn_extrair.pack(side="left", padx=5, pady=5) 

        # Novo frame para "Selecionar Pasta" e a label correspondente
        pasta_frame = ttk.Frame(self, padding=10)
        pasta_frame.pack(side="top", fill="x")  # Coloca numa linha abaixo do frame anterior    

        btn_selecionar_pasta = ttk.Button(
            pasta_frame,
            text="2. Selecionar Pasta com PDFs",
            command=self.selecionar_pasta
        )
        btn_selecionar_pasta.pack(side="left", padx=5, pady=5)

         # Label para mostrar o caminho da pasta selecionada
        self.lbl_pasta = ttk.Label(pasta_frame, text="Nenhuma pasta selecionada.", bootstyle="info")
        self.lbl_pasta.pack(side="left", padx=10, pady=5)  # Fica no mesmo frame do botão

        pasta_frame = ttk.Frame(self, padding=10)
        pasta_frame.pack(side="top", fill="x")  # Coloca numa linha abaixo do frame anterior  

        btn_renomear = ttk.Button(
            pasta_frame,
            text="2. Processar e Renomear Arquivos",
            command=self.Renomear_Thread_Separado,
            bootstyle="primary"
        )
        btn_renomear.pack(side="left", padx=5, pady=5)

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
        print(f"Log recebido: {mensagem}")  # Diagnóstico
        self.log_text.config(state="normal")
        self.log_text.insert(tk.END, f"{time.strftime('%H:%M:%S')} - {mensagem}\n")
        self.log_text.config(state="disabled")
        self.log_text.see(tk.END)

    def selecionar_pasta(self):
        """
        Método que chama a função global Selecionar_Pasta e atualiza a interface.
        """
        self.pasta_selecionada = Selecionar_Pasta(self.lbl_pasta, self.log)

    def Renomear_Thread_Separado(self):

        self.Processar_e_Renomear.start(self.log,self.pasta_selecionada,Extrair_textoPDF,Extrair_Numeros)

if __name__ == "__main__":
    app = UploaderApp()
    app.mainloop()





















































"""# Classe principal da aplicação com a interface gráfica
class UploaderApp(ttk.Window):
    
    def __init__(self):
        super().__init__(themename="darkly")  # Inicializa a interface
        self.title("Ferramenta de Extração e Renomeação de PDFs")
        self.geometry("908x800")
        
        self.pasta_selecionada = ""
        self.driver = None

        # Cria os widgets da interface
        self.create_widgets()

    def create_widgets(self):
        # Frame para os botões de controle
        control_frame = ttk.Frame(self, padding=10)
        control_frame.pack(side="top", fill="x")

        btn_extrair = ttk.Button(
            control_frame,
            text="1. Salvar Anexos do Email",
        command=lambda: salvar_anexos_escaneados_outlook(self.log)  # Passa self.log como argumento
        )
        btn_extrair.pack(side="left", padx=5, pady=5)

        

        btn_Selecionar_Pasta = ttk.Button(
            action_frame,
            text="2. Selecionar Pasta com PDFs",
            command=self.Selecionar_Pasta
        )
        btn_Selecionar_Pasta.pack(side="left", padx=5, pady=5)
        

        
        # Botão para processar e renomear
        btn_renomear = ttk.Button(
            action_frame,
            text="2. Processar e Renomear Arquivos",
            command=self.Renomear_Thread_Separado,
            bootstyle="primary"
        )
        btn_renomear.pack(side="left", padx=5, pady=5)
        

        # Label para mostrar o caminho da pasta
        self.lbl_pasta = ttk.Label(control_frame, text="Nenhuma pasta selecionada.", bootstyle="info")
        self.lbl_pasta.pack(side="left", padx=10, pady=5)

        # Frame para os botões de ação
        action_frame = ttk.Frame(self, padding=10)
        action_frame.pack(side="top", fill="x")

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
        Adiciona uma mensagem ao log de atividades da GUI.
        self.log_text.config(state="normal")
        self.log_text.insert(tk.END, f"{time.strftime('%H:%M:%S')} - {mensagem}\n")
        self.log_text.config(state="disabled")
        self.log_text.see(tk.END)  # Rola para o final do texto

    







if __name__ == "__main__":
    app = UploaderApp()
    app.mainloop()"""