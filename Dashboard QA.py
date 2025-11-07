import pandas as pd
from sqlalchemy import create_engine
import win32com.client as win32
import tkinter as tk
from tkinter import messagebox
from datetime import datetime
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.user_credential import UserCredential
from io import BytesIO
import tempfile
import os

# Variável global para controlar a execução
parar_execucao = False

# URL do arquivo no SharePoint (variável imutável)
URL_ARQUIVO_SHAREPOINT = "/teams/Planejamento-Kraft-Heinz/Shared Documents/Dashboard.xlsx"

def executar_processo():
    """Executa o processo de consulta e atualização do Excel."""
    global parar_execucao
    estado_label.config(text="Executando...", fg="green")
    parar_execucao = False

    # Configurações de conexão SQL
    sql_username = 'WMBRGASP1_RO'
    sql_password = 'wmbrgas2025roDlx91prd'
    host = 'USMEGAP130-SCAN.PHX-DC.DHL.COM'
    port = '1521'
    service_name = 'ODA66PRD_RPT'

    # Criar a string de conexão SQL
    dsn = f'oracle+oracledb://{sql_username}:{sql_password}@{host}:{port}/?service_name={service_name}'
    engine = create_engine(dsn)

    # Configurações de autenticação do SharePoint
    sharepoint_username = 'pedroantonio.resendefa@dhl.com'
    sharepoint_password = 'Hamburguerebom1@'
    sharepoint_site_url = "https://dpdhl.sharepoint.com"

    # Autenticação no SharePoint
    credentials = UserCredential(sharepoint_username, sharepoint_password)
    ctx = ClientContext(sharepoint_site_url).with_credentials(credentials)

    def loop_execucao():
        """Loop de execução do processo."""
        global parar_execucao
        if not parar_execucao:
            sql_query = """
            SELECT
                COUNT(DISTINCT CASE WHEN WRKSTS = 'PEND' AND OPRCOD = 'LPCK' THEN LIST_ID END) AS Listas_Pendentes,
                COUNT(DISTINCT CASE WHEN (WRKSTS = 'ACK' AND OPRCOD = 'LPCK') OR (WRKSTS = 'WAIT' AND OPRCOD = 'LPCK') THEN LIST_ID END) AS Listas_Em_Realização,
                COALESCE(
                    LISTAGG(CASE WHEN ACK_USR_ID IS NOT NULL AND OPRCOD = 'LPCK' THEN ACK_USR_ID END, ', '), 
                    '0'
                ) AS Usuários_Ativos_Picking,
                COUNT(CASE WHEN WRKSTS = 'PEND' AND OPRCOD = 'PCK' THEN WRKREF END) AS Pallet_Pickings_Pendentes,
                COUNT(CASE WHEN (WRKSTS = 'ACK' AND OPRCOD = 'PCK') OR (WRKSTS = 'WAIT' AND OPRCOD = 'PCK') THEN WRKREF END) AS Pallet_Pickings_Em_Realização,
                COALESCE(
                    LISTAGG(CASE WHEN ACK_USR_ID IS NOT NULL AND OPRCOD = 'PCK' THEN ACK_USR_ID END, ', '), 
                    '0'
                ) AS Operadores_Ativos_Pallet_Picking,
                COUNT(CASE WHEN WRKSTS = 'PEND' AND OPRCOD = 'PRP' THEN WRKREF END) AS Reabs_Pendentes,
                COUNT(CASE WHEN (WRKSTS = 'ACK' AND OPRCOD = 'PRP') OR (WRKSTS = 'WAIT' AND OPRCOD = 'PRP') THEN WRKREF END) AS Reabs_Em_Realização,
                COALESCE(
                    LISTAGG(CASE WHEN ACK_USR_ID IS NOT NULL AND OPRCOD = 'PRP' THEN ACK_USR_ID END, ', '), 
                    '0'
                ) AS Operadores_Ativos_Reab,
                COUNT(CASE WHEN WRKSTS = 'PEND' AND OPRCOD = 'TRN' THEN WRKREF END) AS Transfers_Pendentes,
                COUNT(CASE WHEN (WRKSTS = 'ACK' AND OPRCOD = 'TRN') OR (WRKSTS = 'WAIT' AND OPRCOD = 'TRN') THEN WRKREF END) AS Transfers_Em_Realização,
                COALESCE(
                    LISTAGG(CASE WHEN ACK_USR_ID IS NOT NULL AND OPRCOD = 'TRN' THEN ACK_USR_ID END, ', '), 
                    '0'
                ) AS Operadores_Ativos_Transfer
            FROM
                WRKQUE
            """  

            # Executar a consulta SQL e armazenar o resultado em um DataFrame
            df = pd.read_sql(sql_query, con=engine)

            # Adicionar uma nova coluna com a data/hora da última atualização
            df['Última Atualização'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            # Baixar o arquivo do SharePoint
            file_stream = BytesIO()
            ctx.web.get_file_by_server_relative_url(URL_ARQUIVO_SHAREPOINT).download(file_stream)
            file_stream.seek(0)

            # Criar um arquivo temporário para salvar o conteúdo do arquivo Excel
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as temp_file:
                temp_file.write(file_stream.getvalue())
                temp_file_path = temp_file.name

            # Verificar se o arquivo temporário é um arquivo Excel válido
            try:
                # Abrir o Excel e a planilha existente
                excel_app = win32.gencache.EnsureDispatch('Excel.Application')
                excel_app.Visible = True
                workbook = excel_app.Workbooks.Open(temp_file_path)
                sheet = workbook.Sheets('Base')

                # Limpar a planilha existente
                sheet.Cells.Clear()

                # Escrever os nomes das colunas na planilha
                for c in range(df.shape[1]):
                    sheet.Cells(1, c + 1).Value = df.columns[c]

                # Escrever os dados do DataFrame na planilha, começando da linha 2
                for r in range(df.shape[0]):
                    for c in range(df.shape[1]):
                        sheet.Cells(r + 2, c + 1).Value = df.iat[r, c]

                # Salvar o arquivo Excel atualizado
                workbook.Save()  # Salvar as alterações no arquivo Excel
                workbook.Close()  # Fechar o workbook

                # Fazer o upload do arquivo atualizado de volta para o SharePoint
                with open(temp_file_path, 'rb') as file:
                    ctx.web.get_file_by_server_relative_url(URL_ARQUIVO_SHAREPOINT).upload(file.read(), overwrite=True)

            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao processar o arquivo Excel: {e}")

            # Remover o arquivo temporário
            os.remove(temp_file_path)

            # Chamar a função novamente após um intervalo
            root.after(60000, loop_execucao)

        else:
            estado_label.config(text="Parado", fg="red")

    loop_execucao()

def parar_execucao_func():
    """Parar a execução do processo."""
    global parar_execucao
    parar_execucao = True
    estado_label.config(text="Parado", fg="red")
    messagebox.showinfo("Encerramento", "A execução foi encerrada.")

# Criar a interface gráfica
root = tk.Tk()
root.title("Dashboard automatizado site KHC")

# Label para o título do dashboard
titulo_label = tk.Label(root, text="Dashboard automatizado site KHC", font=("Helvetica", 14, "bold"))
titulo_label.pack(pady=10)

# Label para mostrar o estado da execução
estado_label = tk.Label(root, text="Parado", fg="red", font=("Helvetica", 12))
estado_label.pack(pady=10)

# Botão para iniciar o processo
botao_iniciar = tk.Button(root, text="Iniciar Processo", command=executar_processo)
botao_iniciar.pack(pady=10)

# Botão para parar o processo
botao_parar = tk.Button(root, text="Parar Execução", command=parar_execucao_func)
botao_parar.pack(pady=10)

# Iniciar o loop da interface gráfica
root.mainloop()