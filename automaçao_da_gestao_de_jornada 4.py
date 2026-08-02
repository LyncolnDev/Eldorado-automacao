import win32com.client as win32
from pathlib import Path
import unicodedata
import re
import pandas as pd
import os
import warnings

warnings.simplefilter("ignore", UserWarning)

# --- Funções auxiliares ---
def limpar_texto(texto):
    texto = unicodedata.normalize('NFD', texto)
    texto = texto.encode('ascii', 'ignore').decode('utf-8')
    texto = re.sub(r'[^A-Z0-9 ]', '', texto.upper())
    return texto.strip()

def encontrar_nome_por_matricula_parcial(matricula_parcial, matricula_nome_dict):
    correspondencias = {m: n for m, n in matricula_nome_dict.items() if str(m).endswith(matricula_parcial)}

    if len(correspondencias) == 0:
        return None
    elif len(correspondencias) == 1:
        return list(correspondencias.values())[0]
    else:
        print(f"Múltiplas correspondências encontradas para '{matricula_parcial}':")
        for i, (mat, nome) in enumerate(correspondencias.items(), 1):
            print(f"{i}. Matrícula: {mat} - Nome: {nome}")

        escolha = 0
        while escolha < 1 or escolha > len(correspondencias):
            try:
                escolha = int(input("Escolha o número correto: "))
            except:
                pass

        return list(correspondencias.values())[escolha - 1]

# --- Carregar planilha ---
caminho_planilha = r"C:\Users\Usuarioseu\Downloads\PASTA DE USO DE TRABALHO\Controle das Pasta da Rede.xlsx"
                                                                               #planilha onde ta com matriculas e nomes de motorista
planilha = pd.read_excel(caminho_planilha, sheet_name="Motorista")
planilha.columns = [col.strip().upper() for col in planilha.columns]

matricula_col = "MATRICULA"
nome_col = "NOME"

matricula_nome = dict(zip(planilha[matricula_col].astype(str), planilha[nome_col]))

# --- Configuração de pastas ---
base_destino = Path(r"Z:\redes - Monitoramento\Controle de Jornada\Arquivo correção de ponto")  #pasta de rede onde ta pasta dos motorista

# --- Acessar Outlook ---
outlook = win32.Dispatch('outlook.application').GetNamespace('MAPI')

caixa_principal = outlook.Folders[0]

pasta_origem = caixa_principal.Folders["Ponto do Motorista Scann"] #pasta onde ta os e mail com os scann
pasta_destino_email = caixa_principal.Folders["Fichas do Motorista Scann"] #pasta onde os e mail vão ser jogados depois

# --- Carregar todos os e-mails em lista ---
messages = pasta_origem.Items
messages.Sort("[ReceivedTime]", True)

lista_emails = [msg for msg in messages]

if not lista_emails:
    print("Nenhum e-mail encontrado!")
else:
    print(f"{len(lista_emails)} e-mails encontrados. Iniciando processamento...\n")

# --- Loop de processamento ---
for message in lista_emails:

    subject = str(message.Subject).strip()
    matricula_parcial = subject

    nome_final = encontrar_nome_por_matricula_parcial(matricula_parcial, matricula_nome)

    if nome_final:
        print(f"Matrícula '{matricula_parcial}' encontrada. Nome: {nome_final}")
    else:
        print(f"Matrícula '{matricula_parcial}' NÃO encontrada na planilha. Usando a matrícula como nome.")
        nome_final = matricula_parcial

    nome_final = limpar_texto(nome_final)

    if not nome_final:
        print("Nome inválido. Pulando e-mail.")
        continue

    letra = nome_final[0]

    pasta_letra = base_destino / letra
    pasta_letra.mkdir(parents=True, exist_ok=True)

    pasta_destino = pasta_letra / nome_final
    pasta_destino.mkdir(parents=True, exist_ok=True)

    print(f"Salvando arquivos em: {pasta_destino}")

    # --- Verificar se há anexos ---
    if message.Attachments.Count == 0:
        print("E-mail sem anexo.\n")
    else:

        for attachment in message.Attachments:

            caminho_arquivo = pasta_destino / attachment.FileName
            contador = 1

            while caminho_arquivo.exists():
                nome_arquivo = caminho_arquivo.stem
                ext = caminho_arquivo.suffix
                caminho_arquivo = pasta_destino / f"{nome_arquivo}_{contador}{ext}"
                contador += 1

            attachment.SaveASFile(str(caminho_arquivo))

        print("Arquivos salvos com sucesso.\n")

    # --- mover e-mail após processar ---
    message.Move(pasta_destino_email)

print("Processo finalizado.")