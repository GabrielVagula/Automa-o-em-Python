import win32com.client as win32
from pathlib import Path

def Extrair_Anexos_Email2():
    
    #Função para salvar anexos de emails da subpasta 'Escaneados' no Outlook.
    
    def Verificar_EOU_Criar_Pasta2(caminho_pasta):
        """
        Função para verificar se uma pasta existe ou criá-la.
        """
        pasta = Path(caminho_pasta)
        if not pasta.exists():
            print(f"A pasta '{pasta}' não existe. Criando agora...")
            pasta.mkdir(parents=True, exist_ok=True)
            print(f"Pasta criada com sucesso no local: {pasta}")
        else:
            print(f"A pasta já existe no local.")
        return pasta

    # Define o caminho da pasta onde os anexos serão salvos
    destino = Verificar_EOU_Criar_Pasta2(Path.cwd() / "Download de Arquivos Escaneados")
    print(f"Arquivos serão armazenados nesse caminho: {destino}\n")
    print(f"----------------------------------------------------\n")

    try:
        # Conecta ao Outlook
        print("Tentando conectar ao Outlook...")
        outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
        print("Conexão com o Outlook realizada com sucesso!\n")

        # Procura pelo grupo de pastas principal
        grupo_correto = None
        for i in range(1, outlook.Folders.Count + 1):
            grupo = outlook.Folders.Item(i)
            print(f"Grupo de pastas {i}: {grupo.Name}")
            if "Arquivo Morto" not in grupo.Name:
                grupo_correto = grupo
                print(f"\nGrupo de pastas principal encontrado: {grupo.Name}\n")
                break

        if not grupo_correto:
            print("Erro: Não foi possível encontrar o grupo de pastas principal.")
            return

        print(f"Conectado ao grupo de pastas principal: {grupo_correto.Name}\n")
        print(f"----------------------------------------------------\n")

        # Procura pela subpasta "Escaneados"
        subpasta_desejada = "Escaneados"
        try:
            print(f"Tentando acessar a subpasta '{subpasta_desejada}'...")
            subpasta = grupo_correto.Folders[subpasta_desejada]
            print(f"Subpasta encontrada: {subpasta.Name}")

            # Acessa os emails dentro da subpasta
            mensagens = subpasta.Items
            mensagens.Sort("[ReceivedTime]", True)  # Ordena os emails por data (mais recente primeiro)
            print(f"Total de itens encontrados na subpasta '{subpasta_desejada}': {len(mensagens)}\n")

            # Processa os emails da subpasta
            for m in mensagens:
                try:
                    print(f"----------------------------------------------------\n")
                    print(f"Processando email: {m.Subject} | Enviado em: {m.SentOn}")
                    if m.Attachments:
                        for att in m.Attachments:
                            try:
                                filename = att.FileName if att.FileName else "Sem_Nome_Anexo"
                                att.SaveAsFile(destino / filename)
                                print(f"Anexo salvo: {filename}\n")
                            except Exception as e:
                                print(f"Erro ao salvar anexo: {e}\n")
                    else:
                        print("Nenhum anexo encontrado neste email.\n")
                except Exception as e:
                    print(f"Erro ao processar email: {e}\n")
        except KeyError:
            print(f"Erro: Subpasta '{subpasta_desejada}' não encontrada no grupo de pastas principal.\n")
        except Exception as e:
            print(f"Erro ao acessar a subpasta '{subpasta_desejada}': {e}\n")
    except Exception as e:
        print("Erro ao conectar ao Outlook.\n")
        print(f"Detalhes do erro: {e}")

if __name__ == "__main__":
    Extrair_Anexos_Email2()  # Chama a função para executar