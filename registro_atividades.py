import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
from datetime import datetime, timedelta
import os
import csv

# Nome do arquivo Excel
ARQUIVO = "atividades.xlsx"


inicio_tempo = None
contador_ativo = False
alerta_exibido = True  

def agora():
    return datetime.now().strftime("%d/%m/%Y %H:%M:%S")

def preencher_inicio():
    global inicio_tempo, contador_ativo, alerta_exibido
    entrada_data_inicio.delete(0, tk.END)
    entrada_data_inicio.insert(0, agora())
    inicio_tempo = datetime.now()
    contador_ativo = True
    alerta_exibido = False
    atualizar_cronometro()

def preencher_fim():
    global contador_ativo, alerta_exibido
    entrada_data_fim.delete(0, tk.END)
    entrada_data_fim.insert(0, agora())
    contador_ativo = False
    alerta_exibido = False

def atualizar_cronometro():
    global alerta_exibido
    if contador_ativo and inicio_tempo:
        tempo_decorrido = datetime.now() - inicio_tempo
        visor_tempo.config(text=str(tempo_decorrido).split(".")[0]) 
        
# Verificar se passou de 4 horas
        if tempo_decorrido.total_seconds() > 14400 and not alerta_exibido:
            messagebox.showwarning("Alerta", "Cronômetro rodando há mais de 4 horas! Lembre-se de clicar em 'Fim Agora'.")
            alerta_exibido = True
        
        janela.after(1000, atualizar_cronometro)

def salvar_dados():
    global contador_ativo
    data_inicio = entrada_data_inicio.get()
    data_fim = entrada_data_fim.get()
    observacao = entrada_observacao.get("1.0", tk.END).strip()
    categoria = combo_categoria.get()

    if not data_inicio or not data_fim or not categoria:
        messagebox.showerror("Erro", "Preencha todos os campos obrigatórios!")
        return

    if not os.path.exists(ARQUIVO):
        wb = Workbook()
        ws = wb.active
        ws.title = "Atividades"
        ws.append(["Data Início", "Data Fim", "Observação", "Categoria", "Tempo Decorrido"])
        wb.save(ARQUIVO)

    wb = load_workbook(ARQUIVO)
    ws = wb.active

    tempo_execucao = ""
    try:
        t_inicio = datetime.strptime(data_inicio, "%d/%m/%Y %H:%M:%S")
        t_fim = datetime.strptime(data_fim, "%d/%m/%Y %H:%M:%S")
        tempo_execucao = str(t_fim - t_inicio).split(".")[0]
    except:
        tempo_execucao = "Erro cálculo"

    ws.append([data_inicio, data_fim, observacao, categoria, tempo_execucao])
    wb.save(ARQUIVO)

    messagebox.showinfo("Sucesso", "Dados salvos com sucesso!")
    contador_ativo = False
    limpar_campos()

def limpar_campos():
    global inicio_tempo, contador_ativo
    entrada_data_inicio.delete(0, tk.END)
    entrada_data_fim.delete(0, tk.END)
    entrada_observacao.delete("1.0", tk.END)
    combo_categoria.set("")
    visor_tempo.config(text="00:00:00")
    inicio_tempo = None
    contador_ativo = False

def abrir_historico():
    if not os.path.exists(ARQUIVO):
        messagebox.showwarning("Aviso", "Nenhum registro encontrado!")
        return

    historico = tk.Toplevel(janela)
    historico.title("Histórico de Atividades")
    historico.geometry("880x450")

    colunas = ["Data Início", "Data Fim", "Observação", "Categoria", "Tempo Decorrido"]
    tree = ttk.Treeview(historico, columns=colunas, show="headings")

    for col in colunas:
        tree.heading(col, text=col)
        largura = 150
        if col == "Observação":
            largura = 300
        tree.column(col, width=largura)

    scrollbar = ttk.Scrollbar(historico, orient="vertical", command=tree.yview)
    tree.configure(yscroll=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    tree.pack(fill="both", expand=True)

    wb = load_workbook(ARQUIVO)
    ws = wb.active
    for linha in ws.iter_rows(min_row=2, values_only=True):
        tree.insert("", tk.END, values=linha)

def abrir_janela_relatorio():
    relatorio = tk.Toplevel(janela)
    relatorio.title("Gerar Relatório CSV")
    relatorio.geometry("400x250")

    tk.Label(relatorio, text="Data inicial (dd/mm/aaaa):").pack(pady=5)
    entrada_data_ini = tk.Entry(relatorio, width=20)
    entrada_data_ini.pack()

    tk.Label(relatorio, text="Data final (dd/mm/aaaa):").pack(pady=5)
    entrada_data_fim_rel = tk.Entry(relatorio, width=20)
    entrada_data_fim_rel.pack()

    tk.Label(relatorio, text="Categoria:").pack(pady=5)
    categorias_rel = ["Todas",
        "Desenvolvimento",
        "Alteração",
        "RFC",
        "Correção",
        "Criação de conteúdo",
        "Suporte técnico"
    ]
    combo_cat_rel = ttk.Combobox(relatorio, values=categorias_rel, state="readonly")
    combo_cat_rel.current(0)
    combo_cat_rel.pack(pady=5)

    def gerar_csv():
        data_ini_str = entrada_data_ini.get().strip()
        data_fim_str = entrada_data_fim_rel.get().strip()
        categoria_sel = combo_cat_rel.get()

        try:
            data_ini = datetime.strptime(data_ini_str, "%d/%m/%Y") if data_ini_str else None
        except:
            messagebox.showerror("Erro", "Data inicial inválida")
            return
        try:
            data_fim = datetime.strptime(data_fim_str, "%d/%m/%Y") if data_fim_str else None
        except:
            messagebox.showerror("Erro", "Data final inválida")
            return
        if data_ini and data_fim and data_ini > data_fim:
            messagebox.showerror("Erro", "Data inicial deve ser anterior ou igual à data final")
            return

        if not os.path.exists(ARQUIVO):
            messagebox.showwarning("Aviso", "Nenhum registro encontrado!")
            return

        wb = load_workbook(ARQUIVO)
        ws = wb.active

        linhas_filtradas = []
 # Visual
        linhas_filtradas.append(["Data Início", "Data Fim", "Observação", "Categoria", "Tempo Decorrido"])

        for linha in ws.iter_rows(min_row=2, values_only=True):
            dt_inicio_str = linha[0]
            dt_categoria = linha[3]
            try:
                dt_inicio = datetime.strptime(dt_inicio_str, "%d/%m/%Y %H:%M:%S")
            except:
                continue
# Filtros
            if data_ini and dt_inicio.date() < data_ini.date():
                continue
            if data_fim and dt_inicio.date() > data_fim.date():
                continue
            if categoria_sel != "Todas" and dt_categoria != categoria_sel:
                continue
            linhas_filtradas.append(linha)

        if len(linhas_filtradas) == 1:
            messagebox.showinfo("Sem dados", "Nenhum registro corresponde aos filtros.")
            return

        nome_arquivo = f"relatorio_{data_ini_str or 'inicio'}_{data_fim_str or 'fim'}.csv"
        with open(nome_arquivo, mode="w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerows(linhas_filtradas)

        messagebox.showinfo("Relatório gerado", f"Arquivo salvo como:\n{nome_arquivo}")
        relatorio.destroy()

    btn_gerar = tk.Button(relatorio, text="Gerar CSV", command=gerar_csv, bg="blue", fg="white", width=15)
    btn_gerar.pack(pady=15)

janela = tk.Tk()
janela.title("TaskTimer")
janela.geometry("900x650")

tk.Label(janela, text="Data e Início:").pack(pady=8)
frame_inicio = tk.Frame(janela)
frame_inicio.pack()
entrada_data_inicio = tk.Entry(frame_inicio, width=40, font=("Arial", 12))
entrada_data_inicio.pack(side=tk.LEFT, padx=10)
btn_inicio = tk.Button(frame_inicio, text="⏱ Início Agora", command=preencher_inicio, bg="blue", fg="white", font=("Arial", 10))
btn_inicio.pack(side=tk.LEFT)

tk.Label(janela, text="Data e Fim:").pack(pady=8)
frame_fim = tk.Frame(janela)
frame_fim.pack()
entrada_data_fim = tk.Entry(frame_fim, width=40, font=("Arial", 12))
entrada_data_fim.pack(side=tk.LEFT, padx=10)
btn_fim = tk.Button(frame_fim, text="⏱ Fim Agora", command=preencher_fim, bg="red", fg="white", font=("Arial", 10))
btn_fim.pack(side=tk.LEFT)

tk.Label(janela, text="Tempo em execução:").pack(pady=8)
visor_tempo = tk.Label(janela, text="00:00:00", font=("Arial", 20), fg="green")
visor_tempo.pack()

tk.Label(janela, text="Observação:").pack(pady=8)
entrada_observacao = tk.Text(janela, height=6, width=60, font=("Arial", 12))
entrada_observacao.pack()

tk.Label(janela, text="Categoria:").pack(pady=8)
combo_categoria = ttk.Combobox(janela, values=[
    "Desenvolvimento",
    "Alteração",
    "RFC",
    "Correção",
    "Criação de conteúdo",
    "Suporte técnico"
], font=("Arial", 12), width=37)
combo_categoria.pack()

frame_botoes = tk.Frame(janela)
frame_botoes.pack(pady=20)

btn_relatorio = tk.Button(frame_botoes, text="Gerar Relatório CSV", command=abrir_janela_relatorio, bg="purple", fg="white", width=20, font=("Arial", 12))
btn_relatorio.pack(side=tk.LEFT, padx=10)

btn_resetar = tk.Button(frame_botoes, text="Resetar", command=limpar_campos, bg="gray", fg="white", width=15, font=("Arial", 12))
btn_resetar.pack(side=tk.LEFT, padx=10)

btn_historico = tk.Button(frame_botoes, text="Histórico", command=abrir_historico, bg="orange", fg="black", width=15, font=("Arial", 12))
btn_historico.pack(side=tk.LEFT, padx=10)

btn_salvar = tk.Button(frame_botoes, text="Salvar", command=salvar_dados, bg="green", fg="white", width=15, font=("Arial", 12))
btn_salvar.pack(side=tk.LEFT, padx=10)

janela.mainloop()
