import pandas as pd
from sqlalchemy import create_engine
import win32com.client as win32
import os
import tkinter as tk
from tkinter import messagebox, simpledialog
from datetime import datetime  # Import datetime to get the current time

# Variável global para controlar a execução
parar_execucao = False

def obter_caminho_arquivo():
    """Solicita ao usuário o caminho do arquivo Excel."""
    while True:
        caminho_pasta = simpledialog.askstring("Caminho da Pasta", "Por favor, insira o caminho da pasta onde está o arquivo 'Dashboard.xlsx':")
        if caminho_pasta:
            caminho_arquivo = os.path.join(caminho_pasta, 'Dashboard.xlsx')

            # Verificar se o arquivo existe
            if not os.path.exists(caminho_arquivo):
                messagebox.showerror("Erro", f"O arquivo {caminho_arquivo} não foi encontrado. Verifique o caminho e tente novamente.")
            else:
                return caminho_arquivo
        else:
            messagebox.showwarning("Atenção", "Você deve fornecer um caminho.")

def executar_processo():
    """Executa o processo de consulta e atualização do Excel."""
    global parar_execucao
    caminho_arquivo = obter_caminho_arquivo()
    estado_label.config(text="Executando...", fg="green")  # Atualiza o estado para "Executando"
    parar_execucao = False  # Reseta a variável para iniciar o processo

    # Configurações de conexão
    username = 'WMBRGASP1_RO'
    password = 'wmbrgas2025roDlx91prd'
    host = 'USMEGAP130-SCAN.PHX-DC.DHL.COM'
    port = '1521'
    service_name = 'ODA66PRD_RPT'

    # Criar a string de conexão
    dsn = f'oracle+oracledb://{username}:{password}@{host}:{port}/?service_name={service_name}'

    # Criar a engine de conexão
    engine = create_engine(dsn)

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

            # Abrir o Excel e a planilha existente
            excel_app = win32.gencache.EnsureDispatch('Excel.Application')
            excel_app.Visible = True  # Torna o Excel visível
            workbook = excel_app.Workbooks.Open(caminho_arquivo)  # Abre o arquivo Excel
            sheet = workbook.Sheets('Base')  # Nome da planilha a ser sobrescrita

            # Limpar a planilha existente
            sheet.Cells.Clear()

            # Escrever os nomes das colunas na planilha
            for c in range(df.shape[1]):
                sheet.Cells(1, c + 1).Value = df.columns[c]  # Adiciona os nomes das colunas na primeira linha

            # Escrever os dados do DataFrame na planilha, começando da linha 2
            for r in range(df.shape[0]):
                for c in range(df.shape[1]):
                    sheet.Cells(r + 2, c + 1).Value = df.iat[r, c]  # Adiciona os dados a partir da segunda linha

            # Salvar e fechar o workbook se necessário
            # workbook.Save()
            # workbook.Close()

            # Chamar a função novamente após um intervalo
            root.after(60000, loop_execucao)  # Chama a função novamente após 60 segundos

        else:
            estado_label.config(text="Parado", fg="red")  # Atualiza o estado para "Parado"

    loop_execucao()  # Inicia o loop de execução

def parar_execucao_func():
    """Parar a execução do processo."""
    global parar_execucao
    parar_execucao = True
    estado_label.config(text="Parado", fg="red")  # Atualiza o estado para "Parado"
    messagebox.showinfo("Encerramento", "A execução foi encerrada.")

# Criar a interface gráfica
root = tk.Tk()
root.title("Dashboard automatizado site KHC")  # Título da janela

# Label para o título do dashboard
titulo_label = tk.Label(root, text="Dashboard automatizado site KHC", font=("Helvetica", 14, "bold"))
titulo_label.pack(pady=10)

# Label para mostrar o estado da execução
estado_label = tk.Label(root, text="Parado", fg="red", font=("Helvetica", 12))  # Fonte menor
estado_label.pack(pady=10)

# Botão para iniciar o processo
botao_iniciar = tk.Button(root, text="Iniciar Processo", command=executar_processo)
botao_iniciar.pack(pady=10)

# Botão para parar o processo
botao_parar = tk.Button(root, text="Parar Execução", command=parar_execucao_func)
botao_parar.pack(pady=10)

# Iniciar o loop da interface gráfica
root.mainloop()