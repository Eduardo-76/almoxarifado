import os
import json
from datetime import datetime
from typing import Optional
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

def carregar_produtos(almoxarifado='almoxarifado'):
    try:
        with open(f'{almoxarifado}/produtos.json', 'r', encoding='utf-8') as file:
            produtos = json.load(file)
        return produtos
    except FileNotFoundError:
        return {}
    except json.JSONDecodeError:
        return {}
    except Exception as e:
        print(f"Erro ao carregar produtos: {e}")
        return {}

def cadastrar_produto(nome: str, quantidade: int, localizacao: str, categoria: str, descricao: str, almoxarifado='almoxarifado'):
    produtos = carregar_produtos(almoxarifado)
    if nome in produtos:
        messagebox.showerror("Erro", "Produto já cadastrado.")
        return False
    produtos[nome] = {
        'quantidade': quantidade,
        'localizacao': localizacao,
        'categoria': categoria,
        'descricao': descricao
    }
    try:
        with open(f'{almoxarifado}/produtos.json', 'w', encoding='utf-8') as file:
            json.dump(produtos, file, ensure_ascii=False, indent=4)
        return True
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao salvar produto: {e}")
        return False

def atualizar_produto(nome: str, quantidade: Optional[int] = None, localizacao: Optional[str] = None, 
                      categoria: Optional[str] = None, descricao: Optional[str] = None, almoxarifado='almoxarifado'):
    produtos = carregar_produtos(almoxarifado)
    if nome not in produtos:
        messagebox.showerror("Erro", "Produto não encontrado.")
        return False
    if quantidade is not None:
        produtos[nome]['quantidade'] = quantidade
    if localizacao is not None:
        produtos[nome]['localizacao'] = localizacao
    if categoria is not None:
        produtos[nome]['categoria'] = categoria
    if descricao is not None:
        produtos[nome]['descricao'] = descricao
    try:
        with open(f'{almoxarifado}/produtos.json', 'w', encoding='utf-8') as file:
            json.dump(produtos, file, ensure_ascii=False, indent=4)
        return True
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao salvar produto: {e}")
        return False

def remover_produto(nome: str, almoxarifado='almoxarifado'):
    produtos = carregar_produtos(almoxarifado)
    if nome not in produtos:
        messagebox.showerror("Erro", "Produto não encontrado.")
        return False
    del produtos[nome]
    try:
        with open(f'{almoxarifado}/produtos.json', 'w', encoding='utf-8') as file:
            json.dump(produtos, file, ensure_ascii=False, indent=4)
        return True
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao salvar produto: {e}")
        return False

def listar_produtos(almoxarifado='almoxarifado'):
    produtos = carregar_produtos(almoxarifado)
    return produtos

def exportar_para_excel(almoxarifado='almoxarifado', output_dir='relatorios'):
    produtos = carregar_produtos(almoxarifado)
    if not produtos:
        messagebox.showinfo("Info", "Nenhum produto cadastrado.")
        return False
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    df = pd.DataFrame.from_dict(produtos, orient='index')
    output_path = os.path.join(output_dir, f'produtos_almoxarifado_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    try:
        df.to_excel(output_path, engine='openpyxl')
        messagebox.showinfo("Sucesso", f"Dados exportados com sucesso: {output_path}")
        return True
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao exportar dados: {e}")
        return False

def importar_de_excel(file_path: str, almoxarifado='almoxarifado'):
    try:
        df = pd.read_excel(file_path, engine='openpyxl')
        produtos = df.to_dict(orient='index')
        produtos = {str(k): v for k, v in produtos.items()}
        with open(f'{almoxarifado}/produtos.json', 'w', encoding='utf-8') as file:
            json.dump(produtos, file, ensure_ascii=False, indent=4)
        messagebox.showinfo("Sucesso", "Dados importados com sucesso.")
        return True
    except FileNotFoundError:
        messagebox.showerror("Erro", "Arquivo Excel não encontrado.")
        return False
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao importar dados: {e}")
        return False

def gerar_relatorio_pdf(almoxarifado='almoxarifado', output_dir='relatorios'):
    from fpdf import FPDF
    produtos = carregar_produtos(almoxarifado)
    if not produtos:
        messagebox.showinfo("Info", "Nenhum produto cadastrado.")
        return False
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Arial", size=10)

    # Parâmetros da imagem
    imagem_path = "logomoraes.png"
    imagem_largura = 40  # ajuste conforme necessário

    # Centraliza a imagem
    pagina_largura = pdf.w - 2 * pdf.l_margin
    x_centralizado = (pagina_largura - imagem_largura) / 2 + pdf.l_margin

    # Adiciona imagem no topo (ajuste o caminho e tamanho conforme necessário)
    # Exemplo: pdf.image("logo.png", x=10, y=8, w=40)
    # Se não tiver imagem, comente a linha abaixo
    try:
        pdf.image(imagem_path, x=x_centralizado, y=8, w=imagem_largura)
        pdf.ln(30)  # Espaço após imagem
    except RuntimeError:
        pass  # Se não encontrar a imagem, segue sem ela

    # Título
    pdf.set_text_color(0, 0, 128)  # Azul escuro
    pdf.set_font("Arial", 'B', 14)
    pdf.multi_cell(0, 5, "RELATÓRIO DE PRODUTOS DO ALMOXARIFADO\nMORAES FARDAMENTOS", align='C')
    pdf.cell(0, 10, txt=f"Data: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}", ln=True, align='C')
    pdf.set_text_color(0, 0, 0)  # Preto
    pdf.ln(5)

    # Lista de produtos
    for nome, detalhes in produtos.items():
        pdf.set_text_color(220, 20, 60)  # Vermelho para o nome
        pdf.set_font("Arial", 'B', 12)
        pdf.cell(0, 8, txt=f"Nome: {nome}", ln=True)
        pdf.set_text_color(0, 0, 0)  # Preto para os detalhes
        pdf.set_font("Arial", '', 10)
        for chave, valor in detalhes.items():
            pdf.cell(0, 6, txt=f"  {chave.capitalize()}: {valor}", ln=True)
        pdf.ln(4)
    output_path = os.path.join(output_dir, f'relatorio_almoxarifado_{datetime.now().strftime("%Y%m%d_%H%M%S")}.pdf')
    try:
        pdf.output(output_path)
        messagebox.showinfo("Sucesso", f"Relatório gerado com sucesso: {output_path}")
        return True
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao gerar relatório: {e}")
        return False

def iniciar_interface_grafica(almoxarifado='almoxarifado'):
    root = tk.Tk()
    root.title("Almoxarifado \n Moraes Fardamentos")
    root.geometry("700x650")
    root.configure(bg="#f0f0f0")

    if not os.path.exists(almoxarifado):
        os.makedirs(almoxarifado)

    tk.Label(root, text="Almoxarifado \n Moraes Fardamentos", font=("Arial", 18, "bold"), bg="#f0f0f0").pack(pady=10)

    # Frame de busca
    frame_busca = tk.Frame(root, bg="#f0f0f0")
    frame_busca.pack(pady=5)
    tk.Label(frame_busca, text="Buscar produto:", bg="#f0f0f0").pack(side="left", padx=5)
    entry_busca = tk.Entry(frame_busca, width=30)
    entry_busca.pack(side="left", padx=5)

    # Frame de entrada
    frame_inputs = tk.Frame(root, bg="#f0f0f0")
    frame_inputs.pack(pady=10)

    tk.Label(frame_inputs, text="Nome:", bg="#f0f0f0").grid(row=0, column=0, sticky="e", padx=5, pady=2)
    entry_nome = tk.Entry(frame_inputs, width=30)
    entry_nome.grid(row=0, column=1, padx=5, pady=2)

    tk.Label(frame_inputs, text="Quantidade:", bg="#f0f0f0").grid(row=1, column=0, sticky="e", padx=5, pady=2)
    entry_quantidade = tk.Entry(frame_inputs, width=30)
    entry_quantidade.grid(row=1, column=1, padx=5, pady=2)

    tk.Label(frame_inputs, text="Localização:", bg="#f0f0f0").grid(row=2, column=0, sticky="e", padx=5, pady=2)
    entry_localizacao = tk.Entry(frame_inputs, width=30)
    entry_localizacao.grid(row=2, column=1, padx=5, pady=2)

    tk.Label(frame_inputs, text="Categoria:", bg="#f0f0f0").grid(row=3, column=0, sticky="e", padx=5, pady=2)
    entry_categoria = tk.Entry(frame_inputs, width=30)
    entry_categoria.grid(row=3, column=1, padx=5, pady=2)

    tk.Label(frame_inputs, text="Descrição:", bg="#f0f0f0").grid(row=4, column=0, sticky="e", padx=5, pady=2)
    entry_descricao = tk.Entry(frame_inputs, width=30)
    entry_descricao.grid(row=4, column=1, padx=5, pady=2)

    # Lista de produtos
    frame_lista = tk.Frame(root, bg="#f0f0f0")
    frame_lista.pack(pady=10, fill="both", expand=True)
    lista = tk.Listbox(frame_lista, width=90, height=20, font=("Consolas", 10))
    lista.pack(side="left", fill="both", expand=True)
    scrollbar = tk.Scrollbar(frame_lista)
    scrollbar.pack(side="right", fill="y")
    lista.config(yscrollcommand=scrollbar.set)
    scrollbar.config(command=lista.yview)

    # Funções internas (defina todas antes dos botões!)
    def listar():
        produtos = listar_produtos(almoxarifado)
        lista.delete(0, tk.END)
        if not produtos:
            lista.insert(tk.END, "Nenhum produto cadastrado.")
            return
        for nome, detalhes in produtos.items():
            lista.insert(tk.END, f"Nome: {nome}")
            for chave, valor in detalhes.items():
                lista.insert(tk.END, f"  {chave.capitalize()}: {valor}")
            lista.insert(tk.END, "")

    def buscar():
        termo = entry_busca.get().strip().lower()
        produtos = listar_produtos(almoxarifado)
        lista.delete(0, tk.END)
        if not produtos:
            lista.insert(tk.END, "Nenhum produto cadastrado.")
            return
        achou = False
        for nome, detalhes in produtos.items():
            if termo in nome.lower():
                achou = True
                lista.insert(tk.END, f"Nome: {nome}")
                for chave, valor in detalhes.items():
                    lista.insert(tk.END, f"  {chave.capitalize()}: {valor}")
                lista.insert(tk.END, "")
        if not achou:
            lista.insert(tk.END, "Nenhum produto encontrado.")

    def cadastrar():
        nome = entry_nome.get().strip()
        try:
            quantidade = int(entry_quantidade.get())
        except ValueError:
            messagebox.showerror("Erro", "Quantidade deve ser um número inteiro.")
            return
        localizacao = entry_localizacao.get().strip()
        categoria = entry_categoria.get().strip()
        descricao = entry_descricao.get().strip()
        if not nome:
            messagebox.showerror("Erro", "O campo nome é obrigatório.")
            return
        if cadastrar_produto(nome, quantidade, localizacao, categoria, descricao, almoxarifado):
            messagebox.showinfo("Sucesso", "Produto cadastrado com sucesso.")
            listar()

    def atualizar():
        nome = entry_nome.get().strip()
        quantidade = entry_quantidade.get()
        localizacao = entry_localizacao.get().strip()
        categoria = entry_categoria.get().strip()
        descricao = entry_descricao.get().strip()
        if not nome:
            messagebox.showerror("Erro", "O campo nome é obrigatório.")
            return
        try:
            quantidade = int(quantidade) if quantidade else None
        except ValueError:
            messagebox.showerror("Erro", "Quantidade deve ser um número inteiro.")
            return
        if atualizar_produto(nome, quantidade, localizacao, categoria, descricao, almoxarifado):
            messagebox.showinfo("Sucesso", "Produto atualizado com sucesso.")
            listar()

    def remover():
        nome = entry_nome.get().strip()
        if not nome:
            messagebox.showerror("Erro", "O campo nome é obrigatório.")
            return
        if remover_produto(nome, almoxarifado):
            messagebox.showinfo("Sucesso", "Produto removido com sucesso.")
            listar()

    def gerar_pdf():
        gerar_relatorio_pdf(almoxarifado)

    def exportar_excel():
        exportar_para_excel(almoxarifado)

    def importar_excel():
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if file_path:
            importar_de_excel(file_path, almoxarifado)
            listar()

    def ao_selecionar(event):
        produtos = listar_produtos(almoxarifado)
        selection = lista.curselection()
        if not selection:
            return
        idx = selection[0]
        linha = lista.get(idx)
        if linha.startswith("Nome: "):
            nome = linha.replace("Nome: ", "")
            detalhes = produtos.get(nome)
            if detalhes:
                entry_nome.delete(0, tk.END)
                entry_nome.insert(0, nome)
                entry_quantidade.delete(0, tk.END)
                entry_quantidade.insert(0, detalhes.get("quantidade", ""))
                entry_localizacao.delete(0, tk.END)
                entry_localizacao.insert(0, detalhes.get("localizacao", ""))
                entry_categoria.delete(0, tk.END)
                entry_categoria.insert(0, detalhes.get("categoria", ""))
                entry_descricao.delete(0, tk.END)
                entry_descricao.insert(0, detalhes.get("descricao", ""))

    lista.bind("<<ListboxSelect>>", ao_selecionar)

    # Frame de botões
    frame_botoes = tk.Frame(root, bg="#f0f0f0")
    frame_botoes.pack(pady=10)

    tk.Button(frame_busca, text="Buscar", command=buscar, bg="#2196F3", fg="white").pack(side="left", padx=5)
    tk.Button(frame_botoes, text="Cadastrar Produto", width=20, command=cadastrar, bg="#4CAF50", fg="white").grid(row=0, column=0, padx=5, pady=5)
    tk.Button(frame_botoes, text="Atualizar Produto", width=20, command=atualizar, bg="#2196F3", fg="white").grid(row=0, column=1, padx=5, pady=5)
    tk.Button(frame_botoes, text="Remover Produto", width=20, command=remover, bg="#f44336", fg="white").grid(row=0, column=2, padx=5, pady=5)
    tk.Button(frame_botoes, text="Listar Produtos", width=20, command=listar, bg="#9C27B0", fg="white").grid(row=1, column=0, padx=5, pady=5)
    tk.Button(frame_botoes, text="Gerar Relatório PDF", width=20, command=gerar_pdf, bg="#FF9800", fg="white").grid(row=1, column=1, padx=5, pady=5)
    tk.Button(frame_botoes, text="Exportar para Excel", width=20, command=exportar_excel, bg="#009688", fg="white").grid(row=1, column=2, padx=5, pady=5)
    tk.Button(frame_botoes, text="Importar de Excel", width=20, command=importar_excel, bg="#607D8B", fg="white").grid(row=2, column=1, padx=5, pady=5)

    listar()  # Carrega a lista ao iniciar

    root.mainloop()

if __name__ == "__main__":
    iniciar_interface_grafica()