import tkinter as tk
from tkinter import filedialog, messagebox
import win32com.client
import os
import logging

# Configuração do sistema de Logs
logging.basicConfig(
    filename='automacao_historico.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%d/%m/%Y %H:%M:%S'
)

# --- ONFIGURAÇÃO MODULAR ---
# Esta lista guarda as regras para cada gráfico. 
# Para adicionar mais gráficos, basta criar um novo bloco com chaves { } e separá-lo por vírgula.
CONFIGURACAO_GRAFICOS = [
    {
        "aba_excel": "Slide 5",
        "nome_grafico": "S5G1",
        "slide_ppt": 5,
        "altura_cm": 11.2,
        "largura_cm": 32.1,
        "pos_esq_cm": 0.81, # Posição horizontal (Left)
        "pos_topo_cm": 6.55 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 6",
        "nome_grafico": "S6G1",
        "slide_ppt": 6,
        "altura_cm": 11.2,
        "largura_cm": 16.1,
        "pos_esq_cm": 0.83, # Posição horizontal (Left)
        "pos_topo_cm": 6.52 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 6",
        "nome_grafico": "S6G2",
        "slide_ppt": 6,
        "altura_cm": 11.2,
        "largura_cm": 15.9,
        "pos_esq_cm": 17.04, # Posição horizontal (Left)
        "pos_topo_cm": 6.52 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 7",
        "nome_grafico": "S7G1",
        "slide_ppt": 7,
        "altura_cm": 11.2,
        "largura_cm": 32.1,
        "pos_esq_cm": 0.81, # Posição horizontal (Left)
        "pos_topo_cm": 6.55 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 8",
        "nome_grafico": "S8G1",
        "slide_ppt": 8,
        "altura_cm": 11.2,
        "largura_cm": 32.1,
        "pos_esq_cm": 0.83, # Posição horizontal (Left)
        "pos_topo_cm": 6.52 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 9",
        "nome_grafico": "S9G1",
        "slide_ppt": 9,
        "altura_cm": 11.2,
        "largura_cm": 32.1,
        "pos_esq_cm": 0.83, # Posição horizontal (Left)
        "pos_topo_cm": 6.52 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 10",
        "nome_grafico": "S10G1",
        "slide_ppt": 10,
        "altura_cm": 11.2,
        "largura_cm": 32.1,
        "pos_esq_cm": 0.83, # Posição horizontal (Left)
        "pos_topo_cm": 6.52 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 11",
        "nome_grafico": "S11G1",
        "slide_ppt": 11,
        "altura_cm": 11.1,
        "largura_cm": 16.1,
        "pos_esq_cm": 0.83, # Posição horizontal (Left)
        "pos_topo_cm": 6.57 # Posição vertical (Top)
    },
    {
        "aba_excel": "Slide 11",
        "nome_grafico": "S11G2",
        "slide_ppt": 11,
        "altura_cm": 11.1,
        "largura_cm": 16.1,
        "pos_esq_cm": 17.04, # Posição horizontal (Left)
        "pos_topo_cm": 6.57 # Posição vertical (Top)
    },
    # Exemplo de um segundo gráfico (remova o '#' do início das linhas abaixo para ativar):
    # {
    #     "aba_excel": "slide 8",
    #     "nome_grafico": "S8G1",
    #     "slide_ppt": 8,
    #     "altura_cm": 15.0,
    #     "largura_cm": 20.0,
    #     "pos_esq_cm": 1.5,
    #     "pos_topo_cm": 3.0
    # }
]

def cm_to_points(cm):
    """Converte centímetros em pontos."""
    return cm * 28.3464567

def transferir_grafico(wb_excel, apresentacao_ppt, config):
    """
    Copia o gráfico do Excel, substitui o ano no título se necessário, 
    cola no PPT e ajusta as medidas.
    """
    logging.info(f"Processando: {config['nome_grafico']} (Aba: {config['aba_excel']} -> Slide: {config['slide_ppt']})")
    
    # Trabalhando com o Excel
    planilha = wb_excel.Sheets(config["aba_excel"])
    grafico = planilha.ChartObjects(config["nome_grafico"])

    grafico.Copy()

    # Trabalhando com o PowerPoint
    slide = apresentacao_ppt.Slides(config["slide_ppt"])
    shape_range = slide.Shapes.Paste()
    forma = shape_range(1)

    # Posicionamento e Redimensionamento
    forma.Height = cm_to_points(config["altura_cm"])
    forma.Width = cm_to_points(config["largura_cm"])
    forma.Left = cm_to_points(config["pos_esq_cm"])
    forma.Top = cm_to_points(config["pos_topo_cm"])
    
    logging.info(f"Gráfico {config['nome_grafico']} finalizado com sucesso!")


def selecionar_excel():
    caminho = filedialog.askopenfilename(title="Selecione a Planilha", filetypes=[("Excel", "*.xlsx *.xls *.xlsm")])
    if caminho: lbl_excel.config(text=caminho)

def selecionar_ppt():
    caminho = filedialog.askopenfilename(title="Selecione o PowerPoint", filetypes=[("PowerPoint", "*.pptx *.ppt *.pptm")])
    if caminho: lbl_ppt.config(text=caminho)

def executar_automacao():
    caminho_excel = lbl_excel.cget("text")
    caminho_ppt = lbl_ppt.cget("text")
    
    # Pegando o ano que o usuário digitou
    # ano_digitado = entry_ano.get()

    if "Nenhum" in caminho_excel or "Nenhum" in caminho_ppt:
        messagebox.showwarning("Atenção", "Selecione os dois arquivos.")
        return

    caminho_excel = os.path.abspath(caminho_excel)
    caminho_ppt = os.path.abspath(caminho_ppt)

    logging.info("--- Iniciando automação em lote ---")
    
    excel = None
    ppt = None

    try:
        excel = win32com.client.Dispatch("Excel.Application")
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        excel.Visible = False
        ppt.Visible = True 

        wb = excel.Workbooks.Open(caminho_excel)
        apresentacao = ppt.Presentations.Open(caminho_ppt)

        for item_config in CONFIGURACAO_GRAFICOS:
            transferir_grafico(wb, apresentacao, item_config)

        nome_base, extensao = os.path.splitext(caminho_ppt)
        novo_caminho_ppt = f"{nome_base}_ComGraficos{extensao}"
        apresentacao.SaveAs(novo_caminho_ppt)
        logging.info(f"Salvo como: {novo_caminho_ppt}")
        
        messagebox.showinfo("Sucesso", f"Processamento concluído!\nSalvo em:\n{novo_caminho_ppt}")

    except Exception as e:
        erro_msg = f"Erro: {str(e)}"
        logging.error(erro_msg)
        messagebox.showerror("Erro", erro_msg)

    finally:
        logging.info("Fechando arquivos e encerrando.")
        if excel:
            try: wb.Close(SaveChanges=False)
            except: pass
            excel.Quit()

# Configuração da Interface Gráfica
janela = tk.Tk()
janela.title("Automação Excel -> PowerPoint")
janela.geometry("500x400")
janela.eval('tk::PlaceWindow . center')

tk.Label(janela, text="Transferência em Lote de Gráficos", font=("Arial", 14, "bold")).pack(pady=10)

btn_excel = tk.Button(janela, text="1. Selecionar Planilha Base", command=selecionar_excel, width=30)
btn_excel.pack(pady=5)
lbl_excel = tk.Label(janela, text="Nenhum arquivo Excel selecionado", fg="gray")
lbl_excel.pack(pady=5)

btn_ppt = tk.Button(janela, text="2. Selecionar Apresentação", command=selecionar_ppt, width=30)
btn_ppt.pack(pady=5)
lbl_ppt = tk.Label(janela, text="Nenhum arquivo PowerPoint selecionado", fg="gray")
lbl_ppt.pack(pady=5)

# --- MUDANÇA NA INTERFACE: Texto mais claro para o usuário ---
# tk.Label(janela, text="Ano para o título (Substitui o %ANO%):").pack(pady=(10, 0))
# entry_ano = tk.Entry(janela, width=30)
# entry_ano.pack(pady=5)

tk.Frame(janela, height=2, bd=1, relief=tk.SUNKEN).pack(fill=tk.X, padx=20, pady=10)

btn_executar = tk.Button(janela, text="EXECUTAR AUTOMAÇÃO", command=executar_automacao, bg="green", fg="white", font=("Arial", 10, "bold"))
btn_executar.pack(pady=10)

janela.mainloop()