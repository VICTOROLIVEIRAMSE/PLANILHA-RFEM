import pandas as pd
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox

# A função de processamento principal não precisa de grandes alterações,
# pois sua lógica de ler um arquivo e gerar um arquivo de saída já é sólida.
def processar_reacoes_rfem_excel(caminho_arquivo_excel, arquivo_de_saida):
    """
    Lê um único arquivo Excel do RFEM, consolida os dados de reações de múltiplas
    abas, formata como uma matriz (pivot table) e salva em um novo arquivo Excel.
    """
    # Adicionando prints para acompanhar o processo de cada arquivo
    print(f"--- Iniciando processamento de: {os.path.basename(caminho_arquivo_excel)} ---")
    
    try:
        xls = pd.ExcelFile(caminho_arquivo_excel)
    except FileNotFoundError:
        raise FileNotFoundError(f"O arquivo '{caminho_arquivo_excel}' não foi encontrado.")
    except Exception as e:
        raise Exception(f"Não foi possível ler o arquivo Excel. Verifique se o formato é válido. Erro: {e}")

    # --- Passo 1: Criar mapa de nomes dos Casos de Carga ---
    mapa_nomes = {}
    nome_aba_casos_carga = None
    for nome in xls.sheet_names:
        if "Casos de carga" in nome:
            nome_aba_casos_carga = nome
            break

    if nome_aba_casos_carga:
        print(f"Lendo nomes dos carregamentos da aba '{nome_aba_casos_carga}'...")
        df_casos = pd.read_excel(xls, sheet_name=nome_aba_casos_carga, header=1)
        df_casos.rename(columns={
            df_casos.columns[0]: 'CC_Num',
            'Nombre': 'Nome_Carregamento'
        }, inplace=True)
        df_casos.dropna(subset=['CC_Num', 'Nome_Carregamento'], inplace=True)
        mapa_nomes = pd.Series(
            df_casos['Nome_Carregamento'].values,
            index=df_casos['CC_Num']
        ).to_dict()
        print("Mapeamento de nomes criado com sucesso.")
    else:
        print("Aviso: Aba 'Casos de carga' não encontrada. Os nomes dos carregamentos não serão adicionados.")

    # --- Passo 2: Processar cada aba de reação ---
    lista_de_dataframes = []
    padrao_aba = re.compile(r'CC(\d+)\s*\|\s*Nudos')

    abas_processadas = 0
    for nome_da_aba in xls.sheet_names:
        match = padrao_aba.search(nome_da_aba)
        if match:
            numero_cc = match.group(1)
            caso_de_carga = f"CC{numero_cc}"
            
            nome_descritivo = mapa_nomes.get(caso_de_carga, "").strip()
            nome_completo_coluna = f"{caso_de_carga} - {nome_descritivo}" if nome_descritivo else caso_de_carga
            
            print(f"Processando aba: '{nome_da_aba}' para '{nome_completo_coluna}'...")

            df_temp = pd.read_excel(xls, sheet_name=nome_da_aba, header=1)
            
            df_temp.rename(columns={df_temp.columns[0]: 'Nó'}, inplace=True)
            df_temp.dropna(subset=['Nó'], inplace=True)
            df_temp['Nó'] = pd.to_numeric(df_temp['Nó'], errors='coerce')
            df_temp.dropna(subset=['Nó'], inplace=True)
            df_temp['Nó'] = df_temp['Nó'].astype(int)
            df_temp['Caso de Carga'] = nome_completo_coluna
            
            colunas_desejadas = ['Caso de Carga', 'Nó', 'Px', 'Py', 'Pz', 'Mx', 'My', 'Mz']
            for col in colunas_desejadas:
                if col not in df_temp.columns:
                    df_temp[col] = pd.NA
            
            df_temp = df_temp[colunas_desejadas]
            lista_de_dataframes.append(df_temp)
            abas_processadas += 1

    if not lista_de_dataframes:
        raise ValueError("Nenhuma aba com dados de reação (ex: 'CC1 | Nudos...') foi encontrada no arquivo Excel.")

    print("\nConsolidando todos os dados...")
    df_final = pd.concat(lista_de_dataframes, ignore_index=True)
    
    df_final.rename(columns={
        'Px': 'Px (tf)', 'Py': 'Py (tf)', 'Pz': 'Pz (tf)',
        'Mx': 'Mx (tf.m)', 'My': 'My (tf.m)', 'Mz': 'Mz (tf.m)'
    }, inplace=True)

    colunas_valores_com_unidade = ['Px (tf)', 'Py (tf)', 'Pz (tf)', 'Mx (tf.m)', 'My (tf.m)', 'Mz (tf.m)']
    for col in colunas_valores_com_unidade:
        df_final[col] = pd.to_numeric(df_final[col], errors='coerce').round(2)

    # --- Passo 3: TRANSFORMAÇÃO PARA O FORMATO MATRIZ (PIVOT) ---
    print("Formatando dados para o layout de matriz solicitado...")
    try:
        df_pivot = pd.pivot_table(df_final,
                                  index='Nó',
                                  columns='Caso de Carga',
                                  values=colunas_valores_com_unidade)

        df_pivot = df_pivot.swaplevel(0, 1, axis=1)

        def sort_key_cc(col_name):
            match = re.match(r'CC(\d+)', col_name)
            return int(match.group(1)) if match else 9999
        
        sorted_columns = sorted(df_pivot.columns.levels[0], key=sort_key_cc)
        df_pivot = df_pivot.reindex(columns=sorted_columns, level=0)
        
        df_pivot = df_pivot.reindex(columns=colunas_valores_com_unidade, level=1)

    except Exception as e:
        raise RuntimeError(f"Falha ao tentar formatar os dados para o layout de matriz. Erro: {e}")

    df_pivot.to_excel(arquivo_de_saida, index=True)
    
    print(f"--- Arquivo salvo com sucesso em: {arquivo_de_saida} ---\n")
    return len(df_pivot), abas_processadas

def create_gui():
    """
    Cria e executa a interface gráfica do usuário (GUI) com Tkinter,
    agora com suporte a múltiplos arquivos e seleção de pasta de destino.
    """
    
    # Variáveis para armazenar os caminhos selecionados
    lista_arquivos_entrada = []
    pasta_saida = ""

    def selecionar_arquivos_entrada():
        nonlocal lista_arquivos_entrada
        # askopenfilenames permite selecionar múltiplos arquivos
        arquivos = filedialog.askopenfilenames(
            title="Selecione os arquivos Excel do RFEM",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls"), ("Todos os arquivos", "*.*")]
        )
        if arquivos:
            lista_arquivos_entrada = list(arquivos)
            lbl_arquivo_entrada.config(text=f"{len(lista_arquivos_entrada)} arquivo(s) selecionado(s)")

    def selecionar_pasta_saida():
        nonlocal pasta_saida
        # askdirectory permite selecionar uma pasta
        pasta = filedialog.askdirectory(title="Selecione a pasta para salvar os relatórios")
        if pasta:
            pasta_saida = pasta
            lbl_pasta_saida.config(text=pasta_saida)

    def iniciar_processamento():
        if not lista_arquivos_entrada:
            messagebox.showwarning("Aviso", "Por favor, selecione pelo menos um arquivo de entrada.")
            return

        if not pasta_saida:
            messagebox.showwarning("Aviso", "Por favor, selecione uma pasta de destino para salvar os arquivos.")
            return

        btn_processar.config(state="disabled", text="Processando...")
        root.update_idletasks()
        
        sucessos = 0
        falhas = 0
        erros_msg = []

        for arquivo_entrada in lista_arquivos_entrada:
            try:
                # Monta o nome do arquivo de saída com o sufixo -GR
                base_name = os.path.basename(arquivo_entrada)
                nome, extensao = os.path.splitext(base_name)
                novo_nome = f"{nome}-GR{extensao}"
                caminho_saida = os.path.join(pasta_saida, novo_nome)
                
                processar_reacoes_rfem_excel(arquivo_entrada, caminho_saida)
                sucessos += 1
            
            except Exception as e:
                falhas += 1
                erros_msg.append(f"Erro ao processar '{os.path.basename(arquivo_entrada)}':\n{e}\n")

        btn_processar.config(state="normal", text="Processar Arquivos")

        # Mensagem final resumindo o resultado
        msg_final = f"Processamento concluído!\n\n- {sucessos} arquivo(s) processado(s) com sucesso."
        if falhas > 0:
            msg_final += f"\n- {falhas} arquivo(s) falharam."
            # Para não poluir a tela, você pode mostrar os erros detalhados em outra janela ou log
            print("\n--- DETALHES DOS ERROS ---")
            for erro in erros_msg:
                print(erro)
            messagebox.showerror("Processamento com Falhas", msg_final + "\n\nVerifique o console para mais detalhes sobre os erros.")
        else:
            messagebox.showinfo("Sucesso", msg_final)

    root = tk.Tk()
    root.title("Processador de Reações RFEM v2.0")
    root.geometry("600x250")
    # Define um tamanho mínimo para a janela e a torna ajustável
    root.minsize(width=500, height=220)
    root.resizable(True, True)

    frame = tk.Frame(root, padx=10, pady=10)
    # expand=True e fill="both" fazem o frame se ajustar ao tamanho da janela
    frame.pack(expand=True, fill="both")

    btn_arquivo_entrada = tk.Button(frame, text="Selecionar Arquivo(s) de Entrada...", command=selecionar_arquivos_entrada)
    btn_arquivo_entrada.pack(fill="x", pady=5)
    lbl_arquivo_entrada = tk.Label(frame, text="Nenhum arquivo selecionado...", fg="blue", wraplength=580)
    lbl_arquivo_entrada.pack(fill="x", pady=(0, 10))

    # Alterado para selecionar pasta de destino
    btn_pasta_saida = tk.Button(frame, text="Selecionar Pasta de Destino...", command=selecionar_pasta_saida)
    btn_pasta_saida.pack(fill="x", pady=5)
    lbl_pasta_saida = tk.Label(frame, text="Nenhuma pasta de destino selecionada...", fg="blue", wraplength=580)
    lbl_pasta_saida.pack(fill="x", pady=(0, 10))

    btn_processar = tk.Button(frame, text="Processar Arquivos", bg="#4CAF50", fg="white", font=('Arial', 10, 'bold'), command=iniciar_processamento)
    # ipady aumenta o "padding" interno do botão, deixando-o maior
    btn_processar.pack(fill="x", pady=15, ipady=5)

    root.mainloop()

if __name__ == "__main__":
    create_gui()