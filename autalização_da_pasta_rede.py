import win32com.client as win32
import pandas as pd
from pathlib import Path

# Caminho base
base = Path(r"Z:\redes - Monitoramento\Controle de Jornada\Arquivo correção de ponto")
caminho_excel = r"C:\Users\Usuarioseu\Downloads\PASTA DE USO DE TRABALHO\Controle das Pasta da Rede.xlsx"

dados = []

# Coletar dados
for letra in base.iterdir():
    if letra.is_dir():
        for motorista in letra.iterdir():
            if motorista.is_dir():

                fichas = sum(1 for item in motorista.iterdir() if item.is_file())

                dados.append({
                    "LETRA": letra.name,
                    "NOME": motorista.name,
                    "CORREÇÕES": fichas
                })

# DataFrame
df = pd.DataFrame(dados)

# Evitar erro de tipo
df = df.astype(object).where(pd.notnull(df), "")

# Abrir Excel
excel = win32.Dispatch("Excel.Application")
excel.Visible = False

wb = excel.Workbooks.Open(caminho_excel)

# Selecionar aba REDE
try:
    ws = wb.Worksheets("REDE")
except:
    ws = wb.Worksheets.Add()
    ws.Name = "REDE"

# Limpar conteúdo da aba (sem apagar estrutura do arquivo)
ws.Cells.Clear()

# Escrever tudo de uma vez (rápido e seguro)
data = [df.columns.tolist()] + df.values.tolist()

linhas = len(data)
colunas = len(data[0])

ws.Range(ws.Cells(1, 1), ws.Cells(linhas, colunas)).Value = data
# Intervalo usado
ultimo = ws.Cells(linhas, colunas)

range_tabela = ws.Range(ws.Cells(1, 1), ultimo)

# Criar tabela Excel
tabela = ws.ListObjects.Add(
    1,              # xlSrcRange
    range_tabela,
    None,
    1               # xlYes
)

tabela.Name = "TabelaRede"

# Estilo da tabela
tabela.TableStyle = "TableStyleMedium2"


# Cabeçalho
cabecalho = ws.Range(ws.Cells(1, 1), ws.Cells(1, colunas))

cabecalho.Font.Bold = True
cabecalho.HorizontalAlignment = -4108  # Centralizar
cabecalho.Interior.Color = 15773696
# Fonte geral
range_tabela.Font.Name = "Arial"
range_tabela.Font.Size = 10

# Cabeçalho
cabecalho.Font.Name = "Arial"
cabecalho.Font.Size = 10
cabecalho.Font.Bold = True
cabecalho.Font.Color = 16777215  # Branco

# Corpo
range_tabela.HorizontalAlignment = -4108

# Bordas
range_tabela.Borders.LineStyle = 1

# Ajustar colunas
ws.Columns.AutoFit()

# Salvar e fechar
wb.Save()
wb.Close()
excel.Quit()

print("Atualizado a Planilha")