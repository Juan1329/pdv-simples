import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
from datetime import datetime
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from openpyxl import Workbook
from openpyxl.styles import Font

# --- CONFIGURAÇÕES E DADOS DO PRODUTO ---
COR_AZUL = "#005774"
COR_VERDE = '#388e3c'
COR_BRANCA = '#ffffff'
COR_LARANJA = '#e67e22'
COR_VERDE = "#005774"
COR_CINZA = '#d3d3d3'

# Nomes dos arquivos de banco de dados
PASTA_DADOS = os.path.join(os.path.expanduser('~'), 'PDV Dog Data')
if not os.path.exists(PASTA_DADOS):
    os.makedirs(PASTA_DADOS)

DB_PRODUTOS = os.path.join(PASTA_DADOS, "produtos.json")
DB_VENDAS = os.path.join(PASTA_DADOS, "vendas.json")
DB_USUARIOS = os.path.join(PASTA_DADOS, "usuarios.json")

class PDVApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDV DOG")
        self.root.geometry("1026x768")
        self.root.configure(bg="#2d3436")

        self.itens_venda = {}
        self.total_venda = 0.0
        self.produtos_db = self.carregar_dados(DB_PRODUTOS, {})
        self.vendas_db = self.carregar_dados(DB_VENDAS, [])
        self.vendas_filtradas = []
        self.usuarios_db = self.carregar_dados(DB_USUARIOS, self.criar_usuario_admin_inicial())
        self.usuario_logado = None
        # --- NOVO CÓDIGO PARA CADASTRO EM LOTE ---
        self.produtos_a_salvar = {}
        # ----------------------------------------
        
        # --- Frames para as diferentes telas ---
        self.frame_login = tk.Frame(root, bg="#2d3436")
        self.frame_main = tk.Frame(root, bg="#2d3436")
        self.frame_pagamento = tk.Frame(root, bg="#2d3436")
        self.frame_cadastro = tk.Frame(root, bg="#2d3436")
        self.frame_relatorio = tk.Frame(root, bg="#2d3436")
        self.frame_inventario = tk.Frame(root, bg="#2d3436")
        
        # --- Inicializa todas as telas ---
        self.criar_tela_login()
        self.criar_tela_principal()
        self.criar_tela_pagamento()
        self.criar_tela_cadastro()
        self.criar_tela_relatorio()
        self.criar_tela_inventario()
        
        # Começa com a tela de login
        self.mostrar_frame(self.frame_login)
        
    def zerar_historico_vendas(self):
        """Limpa o histórico de vendas salvando uma lista vazia no arquivo."""
        if messagebox.askyesno("Atenção", "Tem certeza que deseja apagar todo o histórico de vendas? Esta ação é IRREVERSÍVEL."):
            self.vendas_db = []
            self.salvar_dados(self.vendas_db, DB_VENDAS)
            messagebox.showinfo("Sucesso", "O histórico de vendas foi completamente zerado.")
        
    def criar_usuario_admin_inicial(self):
        """Cria um usuário admin inicial se o arquivo de usuários estiver vazio."""
        return {"admin": {"senha": "123", "permissao": "admin"}}
        
    def carregar_dados(self, filename, default_data):
        """Carrega dados de um arquivo JSON. Cria o arquivo se não existir."""
        if os.path.exists(filename) and os.path.getsize(filename) > 0:
            with open(filename, 'r', encoding='utf-8') as f:
                return json.load(f)
        else:
            with open(filename, 'w', encoding='utf-8') as f:
                json.dump(default_data, f, indent=4)
            return default_data

    def salvar_dados(self, data, filename):
        """Salva dados em um arquivo JSON."""
        with open(filename, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=4)
            
    def mostrar_frame(self, frame):
        """Esconde todos os frames e mostra o selecionado."""
        self.frame_login.pack_forget()
        self.frame_main.pack_forget()
        self.frame_pagamento.pack_forget()
        self.frame_cadastro.pack_forget()
        self.frame_relatorio.pack_forget()
        self.frame_inventario.pack_forget()
        frame.pack(fill="both", expand=True)

    def criar_tela_login(self):
        """Cria os elementos da tela de login."""
        frame_corpo = tk.Frame(self.frame_login, bg="#2d3436")
        frame_corpo.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(frame_corpo, text="LOGIN PDV DOG", font=("Arial", 28, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        frame_form = tk.Frame(frame_corpo, bg="#2d3436")
        frame_form.pack(pady=10)
        tk.Label(frame_form, text="Usuário:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").grid(row=0, column=0, pady=5, padx=5, sticky="w")
        self.entry_usuario = tk.Entry(frame_form, font=("Arial", 14))
        self.entry_usuario.grid(row=0, column=1, pady=5, padx=5)
        tk.Label(frame_form, text="Senha:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").grid(row=1, column=0, pady=5, padx=5, sticky="w")
        self.entry_senha = tk.Entry(frame_form, font=("Arial", 14), show="*")
        self.entry_senha.grid(row=1, column=1, pady=5, padx=5)
        self.entry_senha.bind('<Return>', lambda event=None: self.validar_login())
        
        frame_botoes = tk.Frame(frame_corpo, bg="#2d3436")
        frame_botoes.pack(pady=20)
        tk.Button(frame_botoes, text="Entrar", font=("Arial", 14, "bold"), bg="#046822", fg=COR_BRANCA, width=15, command=self.validar_login).pack(side="left", padx=5)
        tk.Button(frame_botoes, text="Cadastrar Usuário", font=("Arial", 14), bg=COR_AZUL, fg=COR_BRANCA, command=self.abrir_janela_cadastro_usuario).pack(side="left", padx=5)
        
        self.entry_usuario.focus_set()

    def validar_login(self):
        """Verifica as credenciais do usuário."""
        usuario = self.entry_usuario.get().strip()
        senha = self.entry_senha.get().strip()

        if usuario in self.usuarios_db and self.usuarios_db[usuario]['senha'] == senha:
            self.usuario_logado = self.usuarios_db[usuario]
            self.usuario_logado['usuario'] = usuario # Salva o nome do usuário no dicionário
            #messagebox.showinfo("Sucesso", "Login realizado com sucesso!")
            self.mostrar_frame(self.frame_main)
            self.label_login.config(text=f"LOGIN: {usuario.upper()} ({self.usuario_logado['permissao'].upper()})")
            self.entry_cod_produto.focus_set()
        else:
            messagebox.showerror("Erro de Login", "Usuário ou senha incorretos. Tente novamente.")
            self.entry_senha.delete(0, tk.END)

    def criar_tela_principal(self):
        """Cria os elementos da tela principal do PDV."""
        frame_cabecalho = tk.Frame(self.frame_main, bg=COR_AZUL, height=80)
        frame_cabecalho.pack(fill="x", side="top")
        tk.Label(frame_cabecalho, text="PET LAR SANTANA", font=("Arial", 24, "bold"), fg=COR_BRANCA, bg=COR_AZUL).pack(side="left", padx=20, pady=10)
        tk.Label(frame_cabecalho, text="VENDA", font=("Arial", 24, "bold"), fg=COR_BRANCA, bg=COR_AZUL).pack(side="left", padx=200, pady=10)
        
        frame_info_logoff = tk.Frame(frame_cabecalho, bg=COR_AZUL)
        frame_info_logoff.pack(side="right", padx=20, pady=10)
        
        self.label_login = tk.Label(frame_info_logoff, text="LOGIN:", font=("Arial", 14), fg=COR_BRANCA, bg=COR_AZUL)
        self.label_login.pack(anchor="e")
        
        btn_logoff = tk.Button(frame_info_logoff, text="Sair", font=("Arial", 10), bg="#ac2503", fg=COR_BRANCA, command=self.logoff)
        btn_logoff.pack(pady=5, anchor="e")
        
        frame_corpo = tk.Frame(self.frame_main, bg="#2d3436")
        frame_corpo.pack(fill="both", expand=True, padx=20, pady=20)
        frame_acoes = tk.Frame(frame_corpo, bg="#2d3436")
        frame_acoes.pack(side="left", padx=20, pady=20)
        tk.Label(frame_acoes, text="AÇÕES", font=("Arial", 18, "bold"), fg=COR_BRANCA, bg="#2d3436").grid(row=0, column=0, columnspan=2, pady=10)
        
        botoes_acoes_func = {
            "CADASTRAR PRODUTO": self.abrir_tela_cadastro,
            "RELAÇÃO DE VENDAS": self.abrir_relatorio,
            "ESTOQUE": self.abrir_inventario,
            "SANGRIA": self.placeholder_acao,
            "CANCELAR": self.limpar_venda,
            "FINALIZAR VENDA": self.abrir_tela_pagamento,
        }
        row_num, col_num = 1, 0
        for texto, cmd in botoes_acoes_func.items():
            btn = tk.Button(frame_acoes, text=texto, font=("Arial", 12, "bold"), bg=COR_VERDE, fg=COR_BRANCA, 
                            width=20, height=5, command=cmd)
            btn.grid(row=row_num, column=col_num, padx=10, pady=10)
            col_num += 1
            if col_num > 1:
                col_num = 0
                row_num += 1

        frame_produtos = tk.Frame(frame_corpo, bg="#2d3436")
        frame_produtos.pack(side="right", padx=20, pady=20)
        tk.Label(frame_produtos, text="Escanear Produto:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").pack(anchor="w", pady=(0, 5))
        self.entry_cod_produto = tk.Entry(frame_produtos, font=("Arial", 14), width=20)
        self.entry_cod_produto.pack(anchor="w", pady=(0, 10))
        self.entry_cod_produto.bind("<Return>", self.adicionar_item_por_enter)
        
        style = ttk.Style()
        style.configure("Treeview.Heading", font=("Arial", 12, "bold"), background="#f0f0f0")
        style.configure("Treeview", font=("Arial", 12))
        self.tabela_produtos = ttk.Treeview(frame_produtos, columns=("codigo", "descricao", "preco"), show="headings")
        self.tabela_produtos.heading("codigo", text="CÓDIGO")
        self.tabela_produtos.heading("descricao", text="DESCRIÇÃO")
        self.tabela_produtos.heading("preco", text="PREÇO")
        self.tabela_produtos.column("codigo", width=80)
        self.tabela_produtos.column("descricao", width=250)
        self.tabela_produtos.column("preco", width=100, anchor="e")
        self.tabela_produtos.pack(pady=10)

        tk.Label(frame_produtos, text="TOTAL:", font=("Arial", 18, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=(20, 5), anchor="w")
        frame_total_valor = tk.Frame(frame_produtos, bg=COR_CINZA, width=450, height=50)
        frame_total_valor.pack(pady=5)
        frame_total_valor.pack_propagate(False)
        self.label_valor = tk.Label(frame_total_valor, text="0.00", font=("Arial", 24, "bold"), fg="#038033", bg=COR_CINZA)
        self.label_valor.pack(side="right", padx=20)

    def logoff(self):
        """Limpa o estado do usuário e retorna para a tela de login."""
        self.usuario_logado = None
        self.entry_usuario.delete(0, tk.END)
        self.entry_senha.delete(0, tk.END)
        self.mostrar_frame(self.frame_login)
        self.entry_usuario.focus_set()
        self.label_login.config(text="LOGIN:") # Limpa o nome do usuário na tela principal

    def placeholder_acao(self):
        """Função placeholder para ações que ainda não foram implementadas."""
        messagebox.showinfo("Ação Não Implementada", "Esta função ainda não está disponível.")

    def criar_tela_pagamento(self):
        """Cria os elementos da tela de pagamento."""
        frame_corpo = tk.Frame(self.frame_pagamento, bg="#2d3436")
        frame_corpo.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(frame_corpo, text="ESCOLHA A FORMA DE PAGAMENTO", font=("Arial", 20, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=25)
        self.label_total_pagamento = tk.Label(frame_corpo, text=f"Total: R$ {self.total_venda:.2f}", 
                                             font=("Arial", 24, "bold"), fg=COR_LARANJA, bg="#2d3436")
        self.label_total_pagamento.pack(pady=20)
        
        # Novas formas de pagamento
        botoes_pagamento = [("Crédito", "#007bff"), ("Débito", "#28c3db"), ("Pix", "#28b148"), ("Dinheiro", "#f7162d"), ("Voucher", "#e6c666")]
        for texto, cor in botoes_pagamento:
            tk.Button(frame_corpo, text=texto, font=("Arial", 16, "bold"), bg=cor, fg=COR_BRANCA, 
                      width=18, height=2, command=lambda t=texto: self.abrir_janela_nome_cachorro(t)).pack(pady=10)
        tk.Button(frame_corpo, text="VOLTAR", font=("Arial", 14), bg=COR_CINZA, fg=COR_BRANCA, 
                  command=self.voltar_para_principal).pack(pady=30)

    # --- NOVO CÓDIGO PARA CADASTRO EM LOTE ---
    def criar_tela_cadastro(self):
        """Cria os elementos da tela de cadastro de produtos com nova funcionalidade de scanner."""
        frame_corpo = tk.Frame(self.frame_cadastro, bg="#2d3436")
        frame_corpo.place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(frame_corpo, text="CADASTRO DE PRODUTO", font=("Arial", 28, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=20)

        # Campos de entrada de dados
        frame_inputs = tk.Frame(frame_corpo, bg="#2d3436")
        frame_inputs.pack(pady=10)
        
        tk.Label(frame_inputs, text="Código:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436", width=12, anchor="w").grid(row=0, column=0, pady=5)
        self.entry_codigo_cadastro = tk.Entry(frame_inputs, font=("Arial", 14), width=30)
        self.entry_codigo_cadastro.grid(row=0, column=1, pady=5)
        self.entry_codigo_cadastro.bind("<Return>", self.buscar_produto_para_cadastro)
        
        self.label_status_cadastro = tk.Label(frame_inputs, text="Escanear ou digitar o código de barras.", font=("Arial", 10), fg=COR_BRANCA, bg="#2d3436")
        self.label_status_cadastro.grid(row=0, column=2, padx=10)
        
        tk.Label(frame_inputs, text="Nome:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436", width=12, anchor="w").grid(row=1, column=0, pady=5)
        self.entry_nome_cadastro = tk.Entry(frame_inputs, font=("Arial", 14), width=30)
        self.entry_nome_cadastro.grid(row=1, column=1, pady=5)
        
        tk.Label(frame_inputs, text="Preço:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436", width=12, anchor="w").grid(row=2, column=0, pady=5)
        self.entry_preco_cadastro = tk.Entry(frame_inputs, font=("Arial", 14), width=30)
        self.entry_preco_cadastro.grid(row=2, column=1, pady=5)
        
        tk.Label(frame_inputs, text="Quantidade:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436", width=12, anchor="w").grid(row=3, column=0, pady=5)
        self.entry_quantidade_cadastro = tk.Entry(frame_inputs, font=("Arial", 14), width=30)
        self.entry_quantidade_cadastro.grid(row=3, column=1, pady=5)
        
        btn_adicionar_lista = tk.Button(frame_inputs, text="Adicionar à Lista", font=("Arial", 14, "bold"), bg=COR_VERDE, fg=COR_BRANCA, width=20, command=self.adicionar_item_cadastro)
        btn_adicionar_lista.grid(row=4, column=0, columnspan=3, pady=20)
        
        # Tabela para pré-visualização dos itens a serem salvos
        style = ttk.Style()
        style.configure("Treeview.Heading", font=("Arial", 12, "bold"))
        style.configure("Treeview", font=("Arial", 12))
        
        self.tabela_cadastro_lote = ttk.Treeview(frame_corpo, columns=("codigo", "nome", "preco", "quantidade"), show="headings", height=10)
        self.tabela_cadastro_lote.heading("codigo", text="CÓDIGO")
        self.tabela_cadastro_lote.heading("nome", text="NOME")
        self.tabela_cadastro_lote.heading("preco", text="PREÇO")
        self.tabela_cadastro_lote.heading("quantidade", text="QUANTIDADE")
        
        self.tabela_cadastro_lote.column("codigo", width=120)
        self.tabela_cadastro_lote.column("nome", width=250)
        self.tabela_cadastro_lote.column("preco", width=100, anchor="e")
        self.tabela_cadastro_lote.column("quantidade", width=100, anchor="e")
        self.tabela_cadastro_lote.pack(pady=10)

        # Botões de ação
        frame_botoes = tk.Frame(frame_corpo, bg="#2d3436")
        frame_botoes.pack(pady=10)
        
        btn_salvar_lote = tk.Button(frame_botoes, text="SALVAR TODOS", font=("Arial", 14, "bold"), bg=COR_VERDE, fg=COR_BRANCA, width=20, command=self.salvar_produtos_em_lote)
        btn_salvar_lote.pack(side="left", padx=10)
        
        btn_voltar = tk.Button(frame_botoes, text="VOLTAR", font=("Arial", 14), bg=COR_CINZA, fg=COR_BRANCA, width=20, command=self.voltar_para_principal)
        btn_voltar.pack(side="left", padx=10)

    def buscar_produto_para_cadastro(self, event):
        codigo = self.entry_codigo_cadastro.get().strip()
        if not codigo:
            self.label_status_cadastro.config(text="Escanear ou digitar o código de barras.")
            self.entry_nome_cadastro.delete(0, tk.END)
            self.entry_preco_cadastro.delete(0, tk.END)
            self.entry_quantidade_cadastro.delete(0, tk.END)
            return
            
        if codigo in self.produtos_db:
            produto = self.produtos_db[codigo]
            self.entry_nome_cadastro.delete(0, tk.END)
            self.entry_nome_cadastro.insert(0, produto['descricao'])
            self.entry_preco_cadastro.delete(0, tk.END)
            self.entry_preco_cadastro.insert(0, f"{produto['preco']:.2f}")
            self.entry_quantidade_cadastro.delete(0, tk.END)
            self.entry_quantidade_cadastro.insert(0, produto['quantidade'])
            self.label_status_cadastro.config(text="Produto EXISTENTE. Atualize a quantidade ou o preço.")
            self.entry_quantidade_cadastro.focus_set()
        else:
            self.entry_nome_cadastro.delete(0, tk.END)
            self.entry_preco_cadastro.delete(0, tk.END)
            self.entry_quantidade_cadastro.delete(0, tk.END)
            self.label_status_cadastro.config(text="NOVO PRODUTO. Preencha os dados.")
            self.entry_nome_cadastro.focus_set()

    def adicionar_item_cadastro(self):
        codigo = self.entry_codigo_cadastro.get().strip()
        nome = self.entry_nome_cadastro.get().strip()
        preco = self.entry_preco_cadastro.get().strip().replace(',', '.')
        quantidade = self.entry_quantidade_cadastro.get().strip()
        
        if not codigo or not nome or not preco or not quantidade:
            messagebox.showwarning("Campos Vazios", "Todos os campos devem ser preenchidos.")
            return

        try:
            preco = float(preco)
            quantidade = int(quantidade)
            if preco < 0 or quantidade < 0:
                raise ValueError("Valores não podem ser negativos.")
            
            self.produtos_a_salvar[codigo] = {
                'descricao': nome,
                'preco': preco,
                'quantidade': quantidade
            }
            
            self.atualizar_tabela_lote()
            
            # Limpa os campos para o próximo item
            self.entry_codigo_cadastro.delete(0, tk.END)
            self.entry_nome_cadastro.delete(0, tk.END)
            self.entry_preco_cadastro.delete(0, tk.END)
            self.entry_quantidade_cadastro.delete(0, tk.END)
            self.entry_codigo_cadastro.focus_set()
            self.label_status_cadastro.config(text="Escanear ou digitar o código de barras.")
        except ValueError as e:
            messagebox.showerror("Erro de Formato", f"Dados inválidos: {e}")

    def atualizar_tabela_lote(self):
        for item in self.tabela_cadastro_lote.get_children():
            self.tabela_cadastro_lote.delete(item)
        
        for codigo, produto in self.produtos_a_salvar.items():
            self.tabela_cadastro_lote.insert("", tk.END, values=(codigo, produto['descricao'], f"R$ {produto['preco']:.2f}", produto['quantidade']))

    def salvar_produtos_em_lote(self):
        if not self.produtos_a_salvar:
            messagebox.showwarning("Nenhum Produto", "Não há produtos na lista para salvar.")
            return

        if messagebox.askyesno("Confirmar Salvar", f"Deseja salvar os {len(self.produtos_a_salvar)} produtos da lista?"):
            for codigo, produto in self.produtos_a_salvar.items():
                self.produtos_db[codigo] = produto
            
            self.salvar_dados(self.produtos_db, DB_PRODUTOS)
            
            # Limpa a lista temporária e a tabela
            self.produtos_a_salvar = {}
            self.atualizar_tabela_lote()
            
            messagebox.showinfo("Sucesso", "Todos os produtos foram salvos com sucesso!")
            self.entry_codigo_cadastro.focus_set()
    
    # Remove a função salvar_produto antiga, pois ela não é mais necessária
    def salvar_produto(self):
        pass # A função não será mais usada, mas a deixamos como placeholder caso seja chamada por engano.
    # ----------------------------------------
    
    def criar_tela_relatorio(self):
        """Cria os elementos da tela de relatório de vendas com um layout de mestre-detalhe."""
        frame_corpo = tk.Frame(self.frame_relatorio, bg="#2d3436")
        frame_corpo.pack(fill="both", expand=True)

        tk.Label(frame_corpo, text="RELAÇÃO DE VENDAS", font=("Arial", 28, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=20)

        # Frame para os filtros de data
        frame_filtros = tk.Frame(frame_corpo, bg="#2d3436")
        frame_filtros.pack(pady=10)
        tk.Label(frame_filtros, text="Data Início:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack(side="left", padx=5)
        self.entry_data_inicio = tk.Entry(frame_filtros, font=("Arial", 12), width=15)
        self.entry_data_inicio.pack(side="left", padx=5)
        tk.Label(frame_filtros, text="Data Fim:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack(side="left", padx=5)
        self.entry_data_fim = tk.Entry(frame_filtros, font=("Arial", 12), width=15)
        self.entry_data_fim.pack(side="left", padx=5)
        tk.Button(frame_filtros, text="Filtrar", font=("Arial", 12, "bold"), command=self.filtrar_e_atualizar_relatorio).pack(side="left", padx=10)

        style = ttk.Style()
        style.configure("Treeview.Heading", font=("Arial", 12, "bold"))

        # PanedWindow para dividir a tela em duas partes
        paned_window = ttk.PanedWindow(frame_corpo, orient=tk.HORIZONTAL)
        paned_window.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # Frame para a tabela de vendas (resumo)
        frame_tabela_vendas = tk.Frame(paned_window, bg="#2d3436")
        paned_window.add(frame_tabela_vendas, weight=1)

        tk.Label(frame_tabela_vendas, text="Vendas do Período", font=("Arial", 16, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=(0, 5))
        
        self.tabela_vendas = ttk.Treeview(frame_tabela_vendas, columns=("data", "hora", "cachorrinho", "usuario", "metodo", "total"), show="headings")
        self.tabela_vendas.heading("data", text="DATA")
        self.tabela_vendas.heading("hora", text="HORA")
        self.tabela_vendas.heading("cachorrinho", text="CACHORRINHO")
        self.tabela_vendas.heading("usuario", text="USUÁRIO")
        self.tabela_vendas.heading("metodo", text="MÉTODO")
        self.tabela_vendas.heading("total", text="TOTAL")
        
        self.tabela_vendas.column("data", width=100)
        self.tabela_vendas.column("hora", width=80)
        self.tabela_vendas.column("cachorrinho", width=150)
        self.tabela_vendas.column("usuario", width=120)
        self.tabela_vendas.column("metodo", width=100)
        self.tabela_vendas.column("total", width=100, anchor="e")
        self.tabela_vendas.pack(fill="both", expand=True)
        
        self.tabela_vendas.bind("<<TreeviewSelect>>", self.exibir_detalhes_venda)

        # Frame para os detalhes da venda
        frame_detalhes = tk.Frame(paned_window, bg="#2d3436")
        paned_window.add(frame_detalhes, weight=1)
        
        tk.Label(frame_detalhes, text="Detalhes da Venda Selecionada", font=("Arial", 16, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=(0, 5))

        self.tabela_detalhes_venda = ttk.Treeview(frame_detalhes, columns=("produto", "quantidade", "valor_unitario", "subtotal"), show="headings")
        self.tabela_detalhes_venda.heading("produto", text="PRODUTO")
        self.tabela_detalhes_venda.heading("quantidade", text="QTD")
        self.tabela_detalhes_venda.heading("valor_unitario", text="VALOR UNIT.")
        self.tabela_detalhes_venda.heading("subtotal", text="SUBTOTAL")
        
        self.tabela_detalhes_venda.column("produto", width=250)
        self.tabela_detalhes_venda.column("quantidade", width=60, anchor="e")
        self.tabela_detalhes_venda.column("valor_unitario", width=100, anchor="e")
        self.tabela_detalhes_venda.column("subtotal", width=100, anchor="e")
        self.tabela_detalhes_venda.pack(fill="both", expand=True)

        frame_botoes_rel = tk.Frame(frame_corpo, bg="#2d3436")
        frame_botoes_rel.pack(pady=10)
        
        # OBTENHA A AUTORIZAÇÃO DE EXCLUSÃO ANTES DE EXCLUIR VENDAS
        # btn_excluir_venda = tk.Button(frame_botoes_rel, text="Excluir Venda", font=("Arial", 14, "bold"), bg="#dc3545", fg=COR_BRANCA, command=self.excluir_venda)
        # btn_excluir_venda.pack(side="left", padx=10)
        
        # ... (botões existentes)
        tk.Button(frame_botoes_rel, text="Exportar para Excel", font=("Arial", 14, "bold"), bg=COR_VERDE, fg=COR_BRANCA, command=self.exportar_para_excel).pack(side="left", padx=10)
        tk.Button(frame_botoes_rel, text="VOLTAR", font=("Arial", 14), bg=COR_CINZA, fg=COR_BRANCA, command=self.voltar_para_principal).pack(side="left", padx=10)
        
        # ADICIONE AQUI O NOVO BOTÃO PARA ZERAR VENDAS
        #btn_zerar_vendas = tk.Button(frame_botoes_rel, text="Zerar Vendas (ADMIN)", font=("Arial", 14, "bold"), bg="#dc3545", fg=COR_BRANCA, command=self.zerar_historico_vendas)
        #btn_zerar_vendas.pack(side="left", padx=10)
        
    def exibir_detalhes_venda(self, event):
        """Exibe os detalhes de uma venda selecionada na tabela."""
        item_selecionado = self.tabela_vendas.focus()
        if not item_selecionado:
            return

        # Limpa a tabela de detalhes
        for item in self.tabela_detalhes_venda.get_children():
            self.tabela_detalhes_venda.delete(item)

        # Obtém os dados da venda selecionada
        dados_venda = self.tabela_vendas.item(item_selecionado, 'values')
        data_venda = dados_venda[0]
        hora_venda = dados_venda[1]
        
        # Encontra o objeto de venda correspondente na lista filtrada
        venda_encontrada = next((v for v in self.vendas_filtradas if v['data_hora'] == f"{data_venda} {hora_venda}"), None)
        
        if venda_encontrada:
            for item in venda_encontrada['itens']:
                cod_produto = item['codigo']
                quantidade = item['quantidade']
                
                info_produto = self.produtos_db.get(cod_produto, {"descricao": "Produto Não Encontrado", "preco": 0.0})
                
                nome_produto = info_produto['descricao']
                valor_unitario = info_produto['preco']
                subtotal = quantidade * valor_unitario
                
                self.tabela_detalhes_venda.insert("", tk.END, values=(
                    nome_produto,
                    quantidade,
                    f"R$ {valor_unitario:.2f}",
                    f"R$ {subtotal:.2f}"
                ))

    def excluir_venda(self):
        """Exclui a venda selecionada na tabela de relatório."""
        item_selecionado = self.tabela_vendas.focus()
        if not item_selecionado:
            messagebox.showwarning("Aviso", "Por favor, selecione uma venda para excluir.")
            return

        # Pega o índice da venda selecionada
        # Isso só funciona porque self.vendas_filtradas está na mesma ordem da tabela
        index = self.tabela_vendas.index(item_selecionado)
        
        # Abre uma janela de autorização para excluir
        dialog = tk.Toplevel(self.root)
        dialog.title("Autorização de Exclusão")
        dialog.geometry("600x300")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="AUTORIZAÇÃO DE ADMIN", font=("Arial", 14, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        tk.Label(dialog, text="Usuário:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_usuario = tk.Entry(dialog, font=("Arial", 12))
        entry_usuario.pack()
        tk.Label(dialog, text="Senha:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_senha = tk.Entry(dialog, font=("Arial", 12), show="*")
        entry_senha.pack()
    
        def validar_admin_e_excluir():
            usuario = entry_usuario.get()
            senha = entry_senha.get()
            if usuario in self.usuarios_db and self.usuarios_db[usuario]['senha'] == senha and self.usuarios_db[usuario]['permissao'] == 'admin':
                dialog.destroy()
                if messagebox.askyesno("Confirmar Exclusão", "Tem certeza que deseja excluir esta venda? Esta ação é irreversível."):
                    try:
                        # Remove a venda do banco de dados principal e do filtro
                        venda_a_excluir = self.vendas_filtradas.pop(index)
                        self.vendas_db.remove(venda_a_excluir)
                        
                        self.salvar_dados(self.vendas_db, DB_VENDAS)
                        self.atualizar_tabela_relatorio(self.vendas_filtradas)
                        messagebox.showinfo("Sucesso", "Venda excluída com sucesso.")
                    except Exception as e:
                        messagebox.showerror("Erro", f"Não foi possível excluir a venda: {e}")
            else:
                messagebox.showerror("Erro de Permissão", "Login de Admin inválido. Ação não autorizada.")
    
        btn_confirmar = tk.Button(dialog, text="Confirmar", font=("Arial", 12), command=validar_admin_e_excluir, bg=COR_VERDE, fg=COR_BRANCA)
        btn_confirmar.pack(pady=10)

    def criar_tela_inventario(self):
        """Cria os elementos da tela de inventário com novas funcionalidades."""
        frame_corpo = tk.Frame(self.frame_inventario, bg="#2d3436")
        frame_corpo.place(relx=0.5, rely=0.5, anchor="center")
        
        tk.Label(frame_corpo, text="ESTOQUE DE PRODUTOS", font=("Arial", 28, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=20)
        
        # Frame de Pesquisa
        frame_pesquisa = tk.Frame(frame_corpo, bg="#2d3436")
        frame_pesquisa.pack(pady=10, fill="x")
        tk.Label(frame_pesquisa, text="Pesquisar por Código ou Nome:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack(side="left", padx=5)
        self.entry_pesquisa_inventario = tk.Entry(frame_pesquisa, font=("Arial", 12), width=30)
        self.entry_pesquisa_inventario.pack(side="left", padx=5)
        
        btn_pesquisar = tk.Button(frame_pesquisa, text="Pesquisar", font=("Arial", 12, "bold"), command=self.pesquisar_produto, bg=COR_VERDE, fg=COR_BRANCA)
        btn_pesquisar.pack(side="left", padx=5)
        
        btn_limpar_pesquisa = tk.Button(frame_pesquisa, text="Limpar", font=("Arial", 12), command=self.limpar_pesquisa, bg=COR_CINZA, fg=COR_BRANCA)
        btn_limpar_pesquisa.pack(side="left", padx=5)

        style = ttk.Style()
        style.configure("Treeview.Heading", font=("Arial", 12, "bold"))
        self.tabela_inventario = ttk.Treeview(frame_corpo, columns=("codigo", "descricao", "preco", "quantidade"), show="headings")
        self.tabela_inventario.heading("codigo", text="CÓDIGO")
        self.tabela_inventario.heading("descricao", text="DESCRIÇÃO")
        self.tabela_inventario.heading("preco", text="PREÇO")
        self.tabela_inventario.heading("quantidade", text="QUANTIDADE")
        self.tabela_inventario.column("codigo", width=80)
        self.tabela_inventario.column("descricao", width=250)
        self.tabela_inventario.column("preco", width=100, anchor="e")
        self.tabela_inventario.column("quantidade", width=100, anchor="e")
        self.tabela_inventario.pack(pady=10)

        # Frame de Ações
        frame_botoes_inv = tk.Frame(frame_corpo, bg="#2d3436")
        frame_botoes_inv.pack(pady=10)
        
        btn_alterar = tk.Button(frame_botoes_inv, text="Alterar Produto", font=("Arial", 14, "bold"), bg=COR_LARANJA, fg=COR_BRANCA, command=lambda: self.abrir_janela_alterar_apagar("alterar"))
        btn_alterar.pack(side="left", padx=10)
        
        btn_apagar = tk.Button(frame_botoes_inv, text="Apagar Produto", font=("Arial", 14, "bold"), bg="#dc3545", fg=COR_BRANCA, command=lambda: self.abrir_janela_alterar_apagar("apagar"))
        btn_apagar.pack(side="left", padx=10)

        btn_voltar = tk.Button(frame_corpo, text="VOLTAR", font=("Arial", 14), bg=COR_CINZA, fg=COR_BRANCA, command=self.voltar_para_principal)
        btn_voltar.pack(pady=20)

    def filtrar_e_atualizar_relatorio(self):
        """Filtra as vendas por data e atualiza a tabela do relatório."""
        data_inicio_str = self.entry_data_inicio.get()
        data_fim_str = self.entry_data_fim.get()
        
        data_inicio = None
        data_fim = None
        
        try:
            if data_inicio_str:
                data_inicio = datetime.strptime(data_inicio_str, "%d-%m-%Y").date()
            if data_fim_str:
                data_fim = datetime.strptime(data_fim_str, "%d-%m-%Y").date()
        except ValueError:
            messagebox.showerror("Erro de Data", "Formato de data inválido. Use dd-mm-yyyy.")
            return

        self.vendas_filtradas = []
        for venda in self.vendas_db:
            venda_data_str = venda['data_hora'].split(' ')[0]
            venda_data = datetime.strptime(venda_data_str, "%d-%m-%Y").date()
            
            if (data_inicio is None or venda_data >= data_inicio) and \
               (data_fim is None or venda_data <= data_fim):
                self.vendas_filtradas.append(venda)
                
        self.atualizar_tabela_relatorio(self.vendas_filtradas)
        self.exibir_detalhes_venda(None)

    def pesquisar_produto(self):
        """Filtra a tabela de inventário com base no termo de pesquisa."""
        termo = self.entry_pesquisa_inventario.get().strip().lower()
        self.atualizar_tabela_inventario(termo)
        
    def limpar_pesquisa(self):
        """Limpa o campo de pesquisa e mostra todos os produtos."""
        self.entry_pesquisa_inventario.delete(0, tk.END)
        self.atualizar_tabela_inventario()

    def atualizar_tabela_inventario(self, termo_pesquisa=""):
        """Carrega os dados de produtos e atualiza a tabela do inventário."""
        for item in self.tabela_inventario.get_children():
            self.tabela_inventario.delete(item)
        
        self.produtos_db = self.carregar_dados(DB_PRODUTOS, {})
        
        for codigo, produto in self.produtos_db.items():
            if termo_pesquisa in codigo.lower() or termo_pesquisa in produto['descricao'].lower():
                self.tabela_inventario.insert("", tk.END, values=(codigo, produto['descricao'], f"R$ {produto['preco']:.2f}", produto['quantidade']))

    def abrir_janela_alterar_apagar(self, acao):
        """Abre a janela de login do gestor antes de permitir a alteração ou exclusão."""
        # Verifica se há um item selecionado na tabela
        item_selecionado = self.tabela_inventario.selection()
        if not item_selecionado:
            messagebox.showwarning("Aviso", f"Selecione um produto para {acao}.")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("Login de Gestor")
        dialog.geometry("300x200")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="LOGIN DE GESTOR", font=("Arial", 14, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        tk.Label(dialog, text="Usuário:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_usuario = tk.Entry(dialog, font=("Arial", 12))
        entry_usuario.pack()
        tk.Label(dialog, text="Senha:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_senha = tk.Entry(dialog, font=("Arial", 12), show="*")
        entry_senha.pack()

        def validar_login():
            usuario = entry_usuario.get()
            senha = entry_senha.get()
            if usuario in self.usuarios_db and self.usuarios_db[usuario]['senha'] == senha:
                permissao = self.usuarios_db[usuario]['permissao']
                if permissao == 'gestor' or permissao == 'admin':
                    dialog.destroy()
                    cod_produto = self.tabela_inventario.item(item_selecionado)['values'][0]
                    if acao == "alterar":
                        self.abrir_janela_editar_produto(cod_produto)
                    elif acao == "apagar":
                        self.apagar_produto(cod_produto)
                else:
                     messagebox.showerror("Erro de Permissão", "Você não tem permissão para realizar esta ação.")
            else:
                messagebox.showerror("Erro", "Usuário ou senha de gestor incorretos.")

        btn_confirmar = tk.Button(dialog, text="Confirmar", font=("Arial", 12), command=validar_login, bg=COR_VERDE, fg=COR_BRANCA)
        btn_confirmar.pack(pady=10)

    def abrir_janela_editar_produto(self, codigo):
        """Abre uma janela para editar os dados do produto selecionado."""
        produto = self.produtos_db.get(codigo)
        if not produto:
            messagebox.showerror("Erro", "Produto não encontrado.")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("Editar Produto")
        dialog.geometry("400x300")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text=f"Editando: {produto['descricao']}", font=("Arial", 16, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        
        campos = {"Código": codigo, "Nome": produto['descricao'], "Preço": produto['preco'], "Quantidade": produto['quantidade']}
        entries = {}
        for nome_campo, valor in campos.items():
            frame_campo = tk.Frame(dialog, bg="#2d3436")
            frame_campo.pack(pady=5, fill="x")
            tk.Label(frame_campo, text=f"{nome_campo}:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436", width=12, anchor="w").pack(side="left", padx=5)
            entry = tk.Entry(frame_campo, font=("Arial", 12), width=20)
            entry.insert(0, valor)
            entry.pack(side="left", padx=5)
            entries[nome_campo] = entry
            
            # Desativa a edição do campo de código
            if nome_campo == "Código":
                entry.config(state="readonly")

        def salvar_edicao():
            try:
                novo_nome = entries["Nome"].get().strip()
                novo_preco = float(entries["Preço"].get().replace(',', '.'))
                nova_quantidade = int(entries["Quantidade"].get())

                if not novo_nome:
                    raise ValueError("O nome do produto não pode ser vazio.")
                if novo_preco < 0 or nova_quantidade < 0:
                    raise ValueError("Preço e quantidade não podem ser negativos.")
                
                self.produtos_db[codigo]['descricao'] = novo_nome
                self.produtos_db[codigo]['preco'] = novo_preco
                self.produtos_db[codigo]['quantidade'] = nova_quantidade
                self.salvar_dados(self.produtos_db, DB_PRODUTOS)
                self.atualizar_tabela_inventario()
                messagebox.showinfo("Sucesso", "Produto alterado com sucesso!")
                dialog.destroy()
            except ValueError as e:
                messagebox.showerror("Erro de Entrada", f"Dados inválidos: {e}")
            except Exception as e:
                messagebox.showerror("Erro", f"Ocorreu um erro ao salvar: {e}")

        btn_salvar = tk.Button(dialog, text="Salvar Alterações", font=("Arial", 14, "bold"), bg=COR_VERDE, fg=COR_BRANCA, command=salvar_edicao)
        btn_salvar.pack(pady=20)
        
    def apagar_produto(self, codigo):
        """Apaga um produto do banco de dados."""
        produto = self.produtos_db.get(codigo)
        if not produto:
            messagebox.showerror("Erro", "Produto não encontrado.")
            return

        if messagebox.askyesno("Confirmar Exclusão", f"Tem certeza que deseja apagar o produto '{produto['descricao']}'? Esta ação não pode ser desfeita."):
            try:
                del self.produtos_db[codigo]
                self.salvar_dados(self.produtos_db, DB_PRODUTOS)
                self.atualizar_tabela_inventario()
                messagebox.showinfo("Sucesso", "Produto apagado com sucesso!")
            except Exception as e:
                messagebox.showerror("Erro", f"Ocorreu um erro ao apagar o produto: {e}")

    def adicionar_item_por_enter(self, event):
        self.adicionar_item()

    def adicionar_item(self):
        """Adiciona um item à venda e atualiza o total."""
        cod_produto = self.entry_cod_produto.get().strip()
        self.entry_cod_produto.delete(0, tk.END)
        if cod_produto in self.produtos_db:
            item = self.produtos_db[cod_produto]
            if item.get('quantidade', 0) > 0:
                self.itens_venda[cod_produto] = self.itens_venda.get(cod_produto, 0) + 1
                self.total_venda += item['preco']
                item['quantidade'] -= 1
                self.atualizar_tabela_e_total()
                self.salvar_dados(self.produtos_db, DB_PRODUTOS)
            else:
                messagebox.showwarning("Sem Estoque", f"Produto '{item['descricao']}' está fora de estoque.")
        else:
            messagebox.showwarning("Erro", f"Produto com código '{cod_produto}' não encontrado.")
        self.entry_cod_produto.focus_set()

    def atualizar_tabela_e_total(self):
        """Limpa e redesenha a tabela de produtos e atualiza o total."""
        for item in self.tabela_produtos.get_children():
            self.tabela_produtos.delete(item)
        for cod, qtd in self.itens_venda.items():
            item_info = self.produtos_db[cod]
            descricao_completa = f"{qtd}x - {item_info['descricao']}"
            self.tabela_produtos.insert("", tk.END, values=(cod, descricao_completa, f"R$ {item_info['preco']:.2f}"))
        self.label_valor.config(text=f"{self.total_venda:.2f}")

    def limpar_venda(self):
        """Limpa toda a venda atual e devolve itens ao estoque."""
        if messagebox.askyesno("Confirmar", "Tem certeza que deseja cancelar a venda atual?"):
            for cod, qtd in self.itens_venda.items():
                self.produtos_db[cod]['quantidade'] += qtd
            self.salvar_dados(self.produtos_db, DB_PRODUTOS)
            self.itens_venda = {}
            self.total_venda = 0.0
            self.atualizar_tabela_e_total()
            self.entry_cod_produto.focus_set()
            messagebox.showinfo("Cancelado", "A venda foi cancelada.")

    def abrir_tela_pagamento(self):
        """Transiciona para a tela de pagamento."""
        if not self.itens_venda:
            messagebox.showwarning("Venda Vazia", "Não há produtos na lista para finalizar a venda.")
            return
        self.label_total_pagamento.config(text=f"Total: R$ {self.total_venda:.2f}")
        self.mostrar_frame(self.frame_pagamento)

    def abrir_tela_cadastro(self):
        """Transiciona para a tela de cadastro de produtos."""
        self.produtos_a_salvar = {} # Limpa a lista temporária ao abrir a tela
        self.atualizar_tabela_lote()
        self.entry_codigo_cadastro.delete(0, tk.END)
        self.entry_nome_cadastro.delete(0, tk.END)
        self.entry_preco_cadastro.delete(0, tk.END)
        self.entry_quantidade_cadastro.delete(0, tk.END)
        self.label_status_cadastro.config(text="Escanear ou digitar o código de barras.")
        self.mostrar_frame(self.frame_cadastro)
        self.entry_codigo_cadastro.focus_set()

    def abrir_relatorio(self):
        """Transiciona para a tela de relatório de vendas."""
        self.vendas_db = self.carregar_dados(DB_VENDAS, [])
        self.vendas_filtradas = self.vendas_db
        self.atualizar_tabela_relatorio(self.vendas_filtradas)
        self.mostrar_frame(self.frame_relatorio)
        self.exibir_detalhes_venda(None)

    def atualizar_tabela_relatorio(self, vendas_a_exibir):
        """Carrega os dados de vendas e atualiza a tabela do relatório."""
        for item in self.tabela_vendas.get_children():
            self.tabela_vendas.delete(item)
        for venda in vendas_a_exibir:
            data = venda['data_hora'].split(' ')[0]
            hora = venda['data_hora'].split(' ')[1]
            cachorrinho = venda.get('nome_cachorro', 'N/A')
            usuario = venda.get('usuario_venda', 'N/A')
            metodo = venda['metodo_pagamento']
            total = f"R$ {venda['total_venda']:.2f}"
            self.tabela_vendas.insert("", tk.END, values=(data, hora, cachorrinho, usuario, metodo, total))

    def exportar_para_pdf(self):
        """Gera um relatório de vendas detalhado em PDF com resumos por período e forma de pagamento."""
        if not self.vendas_filtradas:
            messagebox.showwarning("Nenhum Dado", "Não há vendas para exportar no período selecionado.")
            return

        # Abre a janela de "Salvar Como"
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile=f"Relatorio_Vendas_{datetime.now().strftime('%d-%m-%Y')}.pdf",
            filetypes=[("Arquivos PDF", "*.pdf"), ("Todos os Arquivos", "*.*")]
        )

        if not filename:
            return
        
        filename_str = str(filename)

        # ------------------- Lógica para agrupar e resumir os dados -------------------
        vendas_diarias = {}
        vendas_semanais = {}
        vendas_mensais = {}
        vendas_por_pagamento = {}

        for venda in self.vendas_filtradas:
            venda_datetime = datetime.strptime(venda['data_hora'], "%d-%m-%Y %H:%M:%S")
            data_str = venda_datetime.strftime("%d-%m-%Y")
            mes_ano_str = venda_datetime.strftime("%m-%Y")
            semana_ano_str = f"{venda_datetime.isocalendar()[1]}-{venda_datetime.year}" 
            
            total = venda['total_venda']
            metodo = venda['metodo_pagamento']

            # Resumo por forma de pagamento
            vendas_por_pagamento[metodo] = vendas_por_pagamento.get(metodo, 0) + total

            # Resumo diário
            vendas_diarias[data_str] = vendas_diarias.get(data_str, 0) + total
            
            # Resumo semanal
            vendas_semanais[semana_ano_str] = vendas_semanais.get(semana_ano_str, 0) + total
            
            # Resumo mensal
            vendas_mensais[mes_ano_str] = vendas_mensais.get(mes_ano_str, 0) + total

        # ------------------- Criação do Documento PDF -------------------
        doc = SimpleDocTemplate(filename_str, pagesize=letter)
        story = []
        styles = getSampleStyleSheet()

        # Título do Relatório
        title_style = ParagraphStyle(
            'TitleStyle',
            parent=styles['Heading1'],
            fontSize=20,
            alignment=TA_CENTER,
            spaceAfter=20
        )
        title = Paragraph("Relatório de Vendas - PDV DOG", title_style)
        story.append(title)
        
        # Período do Relatório
        data_inicio = self.entry_data_inicio.get() if self.entry_data_inicio.get() else 'Início'
        data_fim = self.entry_data_fim.get() if self.entry_data_fim.get() else 'Fim'
        filter_text = Paragraph(f"Período: {data_inicio} a {data_fim}", styles['Normal'])
        story.append(filter_text)
        story.append(Spacer(1, 12))

        # ------------------- Seção de Resumo por Período -------------------
        story.append(Paragraph("<b>Resumo de Vendas por Período</b>", styles['Heading2']))
        story.append(Spacer(1, 6))
        
        # Resumo Diário
        story.append(Paragraph("<b>Vendas Diárias</b>", styles['Heading3']))
        data_diaria = [['Data', 'Total']] + [[data, f"R$ {total:.2f}"] for data, total in vendas_diarias.items()]
        table_diaria = Table(data_diaria, colWidths=[150, 150])
        table_diaria.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('ALIGN', (1, 1), (1, -1), 'RIGHT'),
        ]))
        story.append(table_diaria)
        story.append(Spacer(1, 12))

        # Resumo Semanal
        story.append(Paragraph("<b>Vendas Semanais</b>", styles['Heading3']))
        data_semanal = [['Semana', 'Total']] + [[semana, f"R$ {total:.2f}"] for semana, total in vendas_semanais.items()]
        table_semanal = Table(data_semanal, colWidths=[150, 150])
        table_semanal.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('ALIGN', (1, 1), (1, -1), 'RIGHT'),
        ]))
        story.append(table_semanal)
        story.append(Spacer(1, 12))

        # Resumo Mensal
        story.append(Paragraph("<b>Vendas Mensais</b>", styles['Heading3']))
        data_mensal = [['Mês/Ano', 'Total']] + [[mes_ano, f"R$ {total:.2f}"] for mes_ano, total in vendas_mensais.items()]
        table_mensal = Table(data_mensal, colWidths=[150, 150])
        table_mensal.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('ALIGN', (1, 1), (1, -1), 'RIGHT'),
        ]))
        story.append(table_mensal)
        story.append(Spacer(1, 24))

        # ------------------- Seção de Resumo por Forma de Pagamento -------------------
        story.append(Paragraph("<b>Resumo de Vendas por Forma de Pagamento</b>", styles['Heading2']))
        story.append(Spacer(1, 6))
        
        data_pagamento = [['Forma de Pagamento', 'Total']] + [[metodo, f"R$ {total:.2f}"] for metodo, total in vendas_por_pagamento.items()]
        table_pagamento = Table(data_pagamento, colWidths=[200, 150])
        table_pagamento.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.lightgreen),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('ALIGN', (1, 1), (1, -1), 'RIGHT'),
        ]))
        story.append(table_pagamento)
        story.append(Spacer(1, 24))

        # ------------------- Seção da Tabela de Vendas Detalhadas -------------------
        story.append(Paragraph("<b>Detalhes de Vendas</b>", styles['Heading2']))
        story.append(Spacer(1, 12))
        
        venda_title_style = ParagraphStyle(
            'VendaTitleStyle',
            parent=styles['Heading3'],
            fontSize=14,
            spaceAfter=6,
            textColor=colors.blue
        )
        
        table_style_itens = TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ])
        
        for venda in self.vendas_filtradas:
            data_hora = venda['data_hora']
            total_venda = f"R$ {venda['total_venda']:.2f}"
            metodo_pagamento = venda['metodo_pagamento']
            usuario_venda = venda.get('usuario_venda', 'N/A')
            nome_cachorro = venda.get('nome_cachorro', 'N/A')
            
            venda_info_text = f"<b>Data/Hora:</b> {data_hora} | <b>Total:</b> {total_venda} | <b>Método:</b> {metodo_pagamento} | <b>Usuário:</b> {usuario_venda} | <b>Cachorrinho:</b> {nome_cachorro}"
            story.append(Paragraph(venda_info_text, styles['Normal']))
            story.append(Spacer(1, 6))

            data_itens = [['Produto', 'Quantidade', 'Valor Unitário', 'Subtotal']]
            subtotal_venda = 0.0
            for item in venda['itens']:
                codigo_item = item['codigo']
                quantidade_item = item['quantidade']
                
                info_produto = self.produtos_db.get(codigo_item, {"descricao": "Produto Não Encontrado", "preco": 0.0})
                
                nome_produto = info_produto['descricao']
                valor_unitario = info_produto['preco']
                subtotal_item = valor_unitario * quantidade_item
                subtotal_venda += subtotal_item
                
                data_itens.append([
                    nome_produto,
                    quantidade_item,
                    f"R$ {valor_unitario:.2f}",
                    f"R$ {subtotal_item:.2f}"
                ])
                
            table_itens = Table(data_itens, colWidths=[200, 70, 80, 80])
            table_itens.setStyle(table_style_itens)
            story.append(table_itens)
            story.append(Spacer(1, 12))
            
        try:
            doc.build(story)
            messagebox.showinfo("Sucesso", f"Relatório de vendas salvo com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro ao gerar o PDF: {e}")

    def exportar_para_excel(self):
        """Gera um relatório de vendas detalhado em um arquivo Excel."""
        if not self.vendas_filtradas:
            messagebox.showwarning("Nenhum Dado", "Não há vendas para exportar no período selecionado.")
            return

        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"Relatorio_Vendas_{datetime.now().strftime('%d-%m-%Y')}.xlsx",
            filetypes=[("Arquivos Excel", "*.xlsx"), ("Todos os Arquivos", "*.*")]
        )
        if not filename:
            return

        try:
            workbook = Workbook()
            
            # --- Aba de Detalhes de Vendas ---
            ws_detalhes = workbook.active
            ws_detalhes.title = "Detalhes de Vendas"
            
            # Cabeçalho da tabela de detalhes
            header = ['Data', 'Hora', 'Cachorrinho', 'Usuário', 'Método Pagamento', 'Total Venda', 
                      'Código Produto', 'Produto', 'Quantidade', 'Preço Unitário', 'Subtotal Item']
            ws_detalhes.append(header)
            
            # Estilo para o cabeçalho
            bold_font = Font(bold=True)
            for cell in ws_detalhes[1]:
                cell.font = bold_font

            # Preencher a tabela de detalhes
            for venda in self.vendas_filtradas:
                data_venda = venda['data_hora'].split(' ')[0]
                hora_venda = venda['data_hora'].split(' ')[1]
                cachorrinho = venda.get('nome_cachorro', 'N/A')
                usuario = venda.get('usuario_venda', 'N/A')
                metodo = venda['metodo_pagamento']
                total = venda['total_venda']

                for item in venda['itens']:
                    codigo_item = item['codigo']
                    quantidade_item = item['quantidade']
                    
                    info_produto = self.produtos_db.get(codigo_item, {"descricao": "Produto Não Encontrado", "preco": 0.0})
                    nome_produto = info_produto['descricao']
                    valor_unitario = info_produto['preco']
                    subtotal_item = valor_unitario * quantidade_item

                    row = [
                        data_venda,
                        hora_venda,
                        cachorrinho,
                        usuario,
                        metodo,
                        total,
                        codigo_item,
                        nome_produto,
                        quantidade_item,
                        valor_unitario,
                        subtotal_item
                    ]
                    ws_detalhes.append(row)

            # --- Aba de Resumos ---
            ws_resumo = workbook.create_sheet(title="Resumo")
            
            vendas_diarias = {}
            vendas_semanais = {}
            vendas_mensais = {}
            vendas_por_pagamento = {}

            for venda in self.vendas_filtradas:
                venda_datetime = datetime.strptime(venda['data_hora'], "%d-%m-%Y %H:%M:%S")
                data_str = venda_datetime.strftime("%d-%m-%Y")
                mes_ano_str = venda_datetime.strftime("%m-%Y")
                semana_ano_str = f"{venda_datetime.isocalendar()[1]}-{venda_datetime.year}" 
                total = venda['total_venda']
                metodo = venda['metodo_pagamento']

                vendas_por_pagamento[metodo] = vendas_por_pagamento.get(metodo, 0) + total
                vendas_diarias[data_str] = vendas_diarias.get(data_str, 0) + total
                vendas_semanais[semana_ano_str] = vendas_semanais.get(semana_ano_str, 0) + total
                vendas_mensais[mes_ano_str] = vendas_mensais.get(mes_ano_str, 0) + total

            # Escrever o resumo diário
            ws_resumo.append(["Vendas Diárias"])
            ws_resumo.append(["Data", "Total"])
            for data, total in vendas_diarias.items():
                ws_resumo.append([data, total])
            ws_resumo.append([])

            # Escrever o resumo semanal
            ws_resumo.append(["Vendas Semanais"])
            ws_resumo.append(["Semana", "Total"])
            for semana, total in vendas_semanais.items():
                ws_resumo.append([semana, total])
            ws_resumo.append([])

            # Escrever o resumo mensal
            ws_resumo.append(["Vendas Mensais"])
            ws_resumo.append(["Mês/Ano", "Total"])
            for mes_ano, total in vendas_mensais.items():
                ws_resumo.append([mes_ano, total])
            ws_resumo.append([])
            
            # Escrever o resumo por forma de pagamento
            ws_resumo.append(["Vendas por Forma de Pagamento"])
            ws_resumo.append(["Forma de Pagamento", "Total"])
            for metodo, total in vendas_por_pagamento.items():
                ws_resumo.append([metodo, total])

            workbook.save(filename)
            messagebox.showinfo("Sucesso", f"Relatório de vendas salvo em Excel com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro ao gerar o Excel: {e}")

    def abrir_inventario(self):
        """Transiciona para a tela de inventário."""
        self.produtos_db = self.carregar_dados(DB_PRODUTOS, {})
        self.atualizar_tabela_inventario()
        self.mostrar_frame(self.frame_inventario)

    def voltar_para_principal(self):
        """Volta para a tela principal."""
        self.mostrar_frame(self.frame_main)
        self.entry_cod_produto.focus_set()

    def finalizar_venda(self, metodo_pagamento, nome_cachorro):
        """Função que gerencia o fluxo de pagamento para cada método."""
        if metodo_pagamento == "Dinheiro":
            self.abrir_janela_dinheiro(nome_cachorro)
        elif metodo_pagamento == "Voucher":
            self.abrir_janela_voucher(nome_cachorro)
        else:
            self.salvar_venda(metodo_pagamento, nome_cachorro)

    def abrir_janela_nome_cachorro(self, metodo_pagamento):
        """Abre uma nova janela para inserir o nome do cachorrinho antes de finalizar a venda."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Finalizar Venda")
        dialog.geometry("400x200")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="NOME DO CACHORRINHO", font=("Arial", 18, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        
        entrada_nome = tk.Entry(dialog, font=("Arial", 14), width=30)
        entrada_nome.pack()
        entrada_nome.focus_set()
        
        def continuar():
            nome = entrada_nome.get().strip()
            dialog.destroy()
            self.finalizar_venda(metodo_pagamento, nome)
        # Bind the Enter key to the continuar function
        entrada_nome.bind('<Return>', lambda event: continuar())
        
        btn_continuar = tk.Button(dialog, text="Continuar", font=("Arial", 14, "bold"), bg=COR_VERDE, fg=COR_BRANCA, command=continuar)
        btn_continuar.pack(pady=20)
        
    def salvar_venda(self, metodo_pagamento, nome_cachorro, **kwargs):
        """Salva a venda no banco de dados."""
        if metodo_pagamento not in ["Dinheiro", "Voucher"]:
            if not messagebox.askyesno("Confirmar Pagamento", f"Confirmar pagamento de R$ {self.total_venda:.2f} com {metodo_pagamento}?"):
                return
        
        venda_atual = {
            "data_hora": datetime.now().strftime("%d-%m-%Y %H:%M:%S"),
            "total_venda": self.total_venda,
            "metodo_pagamento": metodo_pagamento,
            "itens": [{"codigo": cod, "quantidade": qtd} for cod, qtd in self.itens_venda.items()],
            "usuario_venda": self.usuario_logado['usuario'],
            "nome_cachorro": nome_cachorro
        }
        venda_atual.update(kwargs)
        
        try:
            self.vendas_db.append(venda_atual)
            self.salvar_dados(self.vendas_db, DB_VENDAS)
            self.itens_venda = {}
            self.total_venda = 0.0
            self.atualizar_tabela_e_total()
            self.mostrar_frame(self.frame_main)
            self.entry_cod_produto.focus_set()
            messagebox.showinfo("Venda Finalizada", f"Venda de R$ {venda_atual['total_venda']:.2f} concluída com sucesso via {metodo_pagamento}.")
        except Exception as e:
            messagebox.showerror("Erro", f"Ocorreu um erro ao salvar a venda: {e}")

    def abrir_janela_dinheiro(self, nome_cachorro):
        """Abre uma nova janela para o cálculo do troco em pagamentos com dinheiro."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Pagamento em Dinheiro")
        dialog.geometry("600x300")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="TOTAL:", font=("Arial", 18, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        tk.Label(dialog, text=f"R$ {self.total_venda:.2f}", font=("Arial", 24, "bold"), fg=COR_LARANJA, bg="#2d3436").pack(pady=5)
        
        tk.Label(dialog, text="Valor Recebido:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").pack(pady=(20, 5))
        entrada_recebido = tk.Entry(dialog, font=("Arial", 14), width=15)
        entrada_recebido.pack()
        entrada_recebido.focus_set()
        
        label_troco = tk.Label(dialog, text="Troco: R$ 0.00", font=("Arial", 18, "bold"), fg="#068a1c", bg="#2d3436")
        label_troco.pack(pady=10)

        def calcular_troco(event=None):
            try:
                valor_recebido = float(entrada_recebido.get().replace(',', '.'))
                troco = valor_recebido - self.total_venda
                if troco < 0:
                    label_troco.config(text=f"Faltam: R$ {abs(troco):.2f}", fg=COR_LARANJA)
                else:
                    label_troco.config(text=f"Troco: R$ {troco:.2f}", fg="#068a1c")
            except ValueError:
                label_troco.config(text="Valor Inválido", fg=COR_LARANJA)
        
        entrada_recebido.bind("<KeyRelease>", calcular_troco)
        
        def confirmar_pagamento(event=None):
            try:
                valor_recebido = float(entrada_recebido.get().replace(',', '.'))
                if valor_recebido >= self.total_venda:
                    dialog.destroy()
                    if messagebox.askyesno("TROCO", f"TROCO R$ {valor_recebido - self.total_venda:.2f}\nCONFIRMA TROCO?"):
                        self.salvar_venda("Dinheiro", nome_cachorro, valor_recebido=valor_recebido, troco=valor_recebido - self.total_venda)
                else:
                    messagebox.showwarning("Valor Insuficiente", "O valor recebido é menor que o total da venda.")
            except ValueError:
                messagebox.showerror("Erro de Valor", "Por favor, insira um valor numérico válido.")
        
        entrada_recebido.bind('<Return>', confirmar_pagamento)

        btn_confirmar = tk.Button(dialog, text="Confirmar(enter)", font=("Arial", 14, "bold"), bg="#08c046", fg=COR_BRANCA, command=confirmar_pagamento)
        btn_confirmar.pack(pady=10)

    def abrir_janela_voucher(self, nome_cachorro):
        """Abre uma nova janela para inserir o motivo do voucher."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Pagamento com Voucher")
        dialog.geometry("400x200")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="TOTAL:", font=("Arial", 18, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        tk.Label(dialog, text=f"R$ {self.total_venda:.2f}", font=("Arial", 24, "bold"), fg=COR_LARANJA, bg="#2d3436").pack(pady=5)
        
        tk.Label(dialog, text="Motivo do Voucher:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").pack(pady=(20, 5))
        entrada_motivo = tk.Entry(dialog, font=("Arial", 14), width=30)
        entrada_motivo.pack()
        entrada_motivo.focus_set()
        
        def confirmar_pagamento_voucher():
            motivo = entrada_motivo.get().strip()
            if not motivo:
                messagebox.showwarning("Motivo Obrigatório", "Por favor, insira o motivo do voucher.")
                return
            
            dialog.destroy()
            if messagebox.askyesno("Confirmar Pagamento", f"Confirmar pagamento de R$ {self.total_venda:.2f} com Voucher?\nMotivo: {motivo}"):
                self.salvar_venda("Voucher", nome_cachorro, motivo_voucher=motivo)
            
        btn_confirmar = tk.Button(dialog, text="Confirmar", font=("Arial", 14), bg=COR_VERDE, fg=COR_BRANCA, command=confirmar_pagamento_voucher)
        btn_confirmar.pack(pady=10)

    def abrir_janela_cadastro_usuario(self):
        """Abre a janela de login de admin para autorizar o cadastro de novo usuário."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Autorização de Cadastro")
        dialog.geometry("300x200")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()
    
        tk.Label(dialog, text="AUTORIZAÇÃO DE ADMIN", font=("Arial", 14, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        tk.Label(dialog, text="Usuário:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_usuario = tk.Entry(dialog, font=("Arial", 12))
        entry_usuario.pack()
        tk.Label(dialog, text="Senha:", font=("Arial", 12), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_senha = tk.Entry(dialog, font=("Arial", 12), show="*")
        entry_senha.pack()
    
        def validar_admin():
            usuario = entry_usuario.get()
            senha = entry_senha.get()
            if usuario in self.usuarios_db and self.usuarios_db[usuario]['senha'] == senha and self.usuarios_db[usuario]['permissao'] == 'admin':
                dialog.destroy()
                self.abrir_tela_cadastro_usuario_final()
            else:
                messagebox.showerror("Erro", "Login de Admin inválido. Ação não autorizada.")
    
        btn_confirmar = tk.Button(dialog, text="Confirmar", font=("Arial", 12), command=validar_admin, bg=COR_VERDE, fg=COR_BRANCA)
        btn_confirmar.pack(pady=10)

    def abrir_tela_cadastro_usuario_final(self):
        """Cria e exibe a tela de cadastro de um novo usuário."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Cadastro de Usuário")
        dialog.geometry("400x300")
        dialog.configure(bg="#2d3436")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="CADASTRAR NOVO USUÁRIO", font=("Arial", 18, "bold"), fg=COR_BRANCA, bg="#2d3436").pack(pady=10)
        
        tk.Label(dialog, text="Usuário:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_novo_usuario = tk.Entry(dialog, font=("Arial", 14))
        entry_novo_usuario.pack(pady=5)
        
        tk.Label(dialog, text="Senha:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").pack()
        entry_nova_senha = tk.Entry(dialog, font=("Arial", 14), show="*")
        entry_nova_senha.pack(pady=5)
        
        tk.Label(dialog, text="Permissão:", font=("Arial", 14), fg=COR_BRANCA, bg="#2d3436").pack()
        permissao_combobox = ttk.Combobox(dialog, values=["usuario", "gestor", "admin"], state="readonly", font=("Arial", 14))
        permissao_combobox.set("usuario") # Valor padrão
        permissao_combobox.pack(pady=5)

        def salvar_novo_usuario():
            novo_usuario = entry_novo_usuario.get().strip()
            nova_senha = entry_nova_senha.get().strip()
            permissao = permissao_combobox.get()
            
            if not novo_usuario or not nova_senha:
                messagebox.showerror("Erro", "Usuário e senha não podem ser vazios.")
                return

            if novo_usuario in self.usuarios_db:
                messagebox.showerror("Erro", "Usuário já existe. Escolha outro nome.")
                return
            
            self.usuarios_db[novo_usuario] = {"senha": nova_senha, "permissao": permissao}
            self.salvar_dados(self.usuarios_db, DB_USUARIOS)
            messagebox.showinfo("Sucesso", f"Usuário '{novo_usuario}' cadastrado com sucesso com permissão '{permissao}'.")
            dialog.destroy()

        btn_salvar = tk.Button(dialog, text="Salvar", font=("Arial", 14), bg=COR_VERDE, fg=COR_BRANCA, command=salvar_novo_usuario)
        btn_salvar.pack(pady=20)
        
   
if __name__ == "__main__":
    app_root = tk.Tk()
    app = PDVApp(app_root)
    app_root.mainloop()