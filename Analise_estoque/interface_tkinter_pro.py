"""
Interface Profissional para Análise de Estoque - DBSolutions Lab
Versão PRO com recursos avançados e design moderno

Recursos:
- Tema claro/escuro
- Filtros dinâmicos
- Exportação PDF/Excel
- Dashboard com KPIs
- Gráficos interativos avançados
- Menu completo
- Atalhos de teclado
- Configurações persistentes
- Tooltips informativos
- Animações suaves
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import json
import os
from datetime import datetime
from pathlib import Path


class ToolTip:
    """
    Classe para criar tooltips (dicas ao passar o mouse).
    """
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tooltip = None
        self.widget.bind("<Enter>", self.show_tooltip)
        self.widget.bind("<Leave>", self.hide_tooltip)
        
    def show_tooltip(self, event=None):
        x, y, _, _ = self.widget.bbox("insert")
        x += self.widget.winfo_rootx() + 25
        y += self.widget.winfo_rooty() + 25
        
        self.tooltip = tk.Toplevel(self.widget)
        self.tooltip.wm_overrideredirect(True)
        self.tooltip.wm_geometry(f"+{x}+{y}")
        
        label = tk.Label(
            self.tooltip, 
            text=self.text, 
            background="#ffffe0",
            relief="solid",
            borderwidth=1,
            font=("Arial", 9)
        )
        label.pack()
        
    def hide_tooltip(self, event=None):
        if self.tooltip:
            self.tooltip.destroy()
            self.tooltip = None


class ConfigManager:
    """
    Gerenciador de configurações persistentes.
    Salva preferências do usuário em arquivo JSON.
    """
    def __init__(self, config_file="config.json"):
        self.config_file = config_file
        self.default_config = {
            "theme": "light",
            "last_file": "",
            "window_size": "1400x800",
            "show_tooltips": True,
            "auto_refresh": False,
            "export_format": "pdf"
        }
        self.config = self.load_config()
        
    def load_config(self):
        """Carrega configurações do arquivo JSON."""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r') as f:
                    return {**self.default_config, **json.load(f)}
            except:
                return self.default_config.copy()
        return self.default_config.copy()
        
    def save_config(self):
        """Salva configurações no arquivo JSON."""
        with open(self.config_file, 'w') as f:
            json.dump(self.config, f, indent=4)
            
    def get(self, key):
        """Obtém valor de configuração."""
        return self.config.get(key, self.default_config.get(key))
        
    def set(self, key, value):
        """Define valor de configuração."""
        self.config[key] = value
        self.save_config()


class AnalisadorEstoquePRO:
    """
    Interface Profissional para Análise de Estoque.
    
    Arquitetura:
    - Separação de responsabilidades
    - Gerenciamento de estado
    - Configurações persistentes
    - Design patterns (Observer, Strategy)
    """
    
    # Paleta de cores para tema claro
    COLORS_LIGHT = {
        'bg': '#f5f6fa',
        'fg': '#2c3e50',
        'primary': '#3498db',
        'success': '#27ae60',
        'danger': '#e74c3c',
        'warning': '#f39c12',
        'card_bg': '#ffffff',
        'card_border': '#dfe6e9',
        'text_secondary': '#7f8c8d'
    }
    
    # Paleta de cores para tema escuro
    COLORS_DARK = {
        'bg': '#2c3e50',
        'fg': '#ecf0f1',
        'primary': '#3498db',
        'success': '#27ae60',
        'danger': '#e74c3c',
        'warning': '#f39c12',
        'card_bg': '#34495e',
        'card_border': '#1a252f',
        'text_secondary': '#95a5a6'
    }
    
    def __init__(self, root):
        self.root = root
        self.config_manager = ConfigManager()
        
        # Estado da aplicação
        self.df_filtrado = None
        self.total_por_armazem = None
        self.valores_categorias = {}
        self.valor_total = 0
        self.current_file = None
        self.theme = self.config_manager.get("theme")
        self.colors = self.COLORS_LIGHT if self.theme == "light" else self.COLORS_DARK
        
        # Filtros ativos
        self.filtro_categoria = tk.StringVar(value="Todas")
        self.filtro_armazem = tk.StringVar(value="Todos")
        self.filtro_busca = tk.StringVar()
        
        # Configurar janela
        self.setup_window()
        
        # Criar interface
        self.criar_menu()
        self.criar_toolbar()
        self.criar_dashboard()
        self.criar_conteudo_principal()
        self.criar_statusbar()
        
        # Aplicar tema
        self.aplicar_tema()
        
        # Atalhos de teclado
        self.configurar_atalhos()
        
        # Carregar último arquivo (se configurado)
        if self.config_manager.get("last_file") and os.path.exists(self.config_manager.get("last_file")):
            self.root.after(500, lambda: self.carregar_arquivo(self.config_manager.get("last_file")))
            
    def setup_window(self):
        """Configura a janela principal."""
        self.root.title("Análise de Estoque PRO - DBSolutions Lab")
        
        # Tamanho da janela
        window_size = self.config_manager.get("window_size")
        self.root.geometry(window_size)
        
        # Centralizar janela
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
        
        # Ícone (se existir)
        # self.root.iconbitmap('icon.ico')
        
    def criar_menu(self):
        """Cria a barra de menu superior."""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        # Menu Arquivo
        menu_arquivo = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Arquivo", menu=menu_arquivo)
        menu_arquivo.add_command(
            label="Abrir Planilha...", 
            command=lambda: self.carregar_arquivo(),
            accelerator="Ctrl+O"
        )
        menu_arquivo.add_command(
            label="Recarregar", 
            command=self.recarregar_arquivo,
            accelerator="F5"
        )
        menu_arquivo.add_separator()
        menu_arquivo.add_command(
            label="Exportar para PDF", 
            command=lambda: self.exportar_relatorio("pdf")
        )
        menu_arquivo.add_command(
            label="Exportar para Excel", 
            command=lambda: self.exportar_relatorio("excel")
        )
        menu_arquivo.add_separator()
        menu_arquivo.add_command(
            label="Sair", 
            command=self.sair_aplicacao,
            accelerator="Ctrl+Q"
        )
        
        # Menu Visualizar
        menu_visualizar = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Visualizar", menu=menu_visualizar)
        menu_visualizar.add_command(
            label="Alternar Tema", 
            command=self.alternar_tema,
            accelerator="Ctrl+T"
        )
        menu_visualizar.add_separator()
        menu_visualizar.add_command(
            label="Dashboard", 
            command=lambda: self.notebook.select(0)
        )
        menu_visualizar.add_command(
            label="Tabelas", 
            command=lambda: self.notebook.select(1)
        )
        menu_visualizar.add_command(
            label="Gráficos", 
            command=lambda: self.notebook.select(2)
        )
        
        # Menu Ferramentas
        menu_ferramentas = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Ferramentas", menu=menu_ferramentas)
        menu_ferramentas.add_command(
            label="Limpar Filtros", 
            command=self.limpar_filtros,
            accelerator="Ctrl+L"
        )
        menu_ferramentas.add_command(
            label="Configurações...", 
            command=self.abrir_configuracoes
        )
        
        # Menu Ajuda
        menu_ajuda = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Ajuda", menu=menu_ajuda)
        menu_ajuda.add_command(label="Sobre", command=self.mostrar_sobre)
        menu_ajuda.add_command(label="Atalhos", command=self.mostrar_atalhos)
        
    def criar_toolbar(self):
        """Cria a barra de ferramentas."""
        toolbar = tk.Frame(self.root, bg=self.colors['card_bg'], relief=tk.RAISED, bd=1)
        toolbar.pack(side=tk.TOP, fill=tk.X, padx=5, pady=5)
        
        # Botão Abrir
        btn_abrir = tk.Button(
            toolbar,
            text="📂 Abrir",
            command=lambda: self.carregar_arquivo(),
            bg=self.colors['primary'],
            fg='white',
            font=('Arial', 10, 'bold'),
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor='hand2'
        )
        btn_abrir.pack(side=tk.LEFT, padx=2)
        ToolTip(btn_abrir, "Abrir planilha de estoque (Ctrl+O)")
        
        # Botão Recarregar
        btn_reload = tk.Button(
            toolbar,
            text="🔄 Recarregar",
            command=self.recarregar_arquivo,
            bg=self.colors['card_bg'],
            fg=self.colors['fg'],
            font=('Arial', 10),
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor='hand2'
        )
        btn_reload.pack(side=tk.LEFT, padx=2)
        ToolTip(btn_reload, "Recarregar arquivo atual (F5)")
        
        # Separador
        ttk.Separator(toolbar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        # Botão Exportar PDF
        btn_pdf = tk.Button(
            toolbar,
            text="📄 PDF",
            command=lambda: self.exportar_relatorio("pdf"),
            bg=self.colors['danger'],
            fg='white',
            font=('Arial', 10),
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor='hand2'
        )
        btn_pdf.pack(side=tk.LEFT, padx=2)
        ToolTip(btn_pdf, "Exportar relatório em PDF")
        
        # Botão Exportar Excel
        btn_excel = tk.Button(
            toolbar,
            text="📊 Excel",
            command=lambda: self.exportar_relatorio("excel"),
            bg=self.colors['success'],
            fg='white',
            font=('Arial', 10),
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor='hand2'
        )
        btn_excel.pack(side=tk.LEFT, padx=2)
        ToolTip(btn_excel, "Exportar para Excel")
        
        # Separador
        ttk.Separator(toolbar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        # Botão Tema
        btn_tema = tk.Button(
            toolbar,
            text="🌓 Tema",
            command=self.alternar_tema,
            bg=self.colors['card_bg'],
            fg=self.colors['fg'],
            font=('Arial', 10),
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor='hand2'
        )
        btn_tema.pack(side=tk.LEFT, padx=2)
        ToolTip(btn_tema, "Alternar tema claro/escuro (Ctrl+T)")
        
        # Campo de busca (direita)
        tk.Label(
            toolbar, 
            text="🔍", 
            bg=self.colors['card_bg'],
            fg=self.colors['fg'],
            font=('Arial', 12)
        ).pack(side=tk.RIGHT, padx=5)
        
        entry_busca = tk.Entry(
            toolbar,
            textvariable=self.filtro_busca,
            font=('Arial', 10),
            width=25,
            bg='white',
            fg='black'
        )
        entry_busca.pack(side=tk.RIGHT, padx=5)
        entry_busca.bind('<KeyRelease>', lambda e: self.aplicar_filtros())
        ToolTip(entry_busca, "Buscar em todas as tabelas")
        
    def criar_dashboard(self):
        """Cria o dashboard com KPIs."""
        self.frame_dashboard = tk.Frame(self.root, bg=self.colors['bg'])
        self.frame_dashboard.pack(fill=tk.X, padx=10, pady=10)
        
        # Cards de KPIs
        self.cards = {}
        kpis = [
            ("total", "💰 Estoque Total", "R$ 0,00", self.colors['primary']),
            ("categorias", "📦 Categorias", "0", self.colors['success']),
            ("armazens", "🏭 Armazéns", "0", self.colors['warning']),
            ("maior", "⭐ Maior Valor", "R$ 0,00", self.colors['danger'])
        ]
        
        for key, titulo, valor, cor in kpis:
            card = self.criar_card_kpi(self.frame_dashboard, titulo, valor, cor)
            card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)
            self.cards[key] = card
            
    def criar_card_kpi(self, parent, titulo, valor, cor):
        """Cria um card de KPI."""
        card = tk.Frame(
            parent, 
            bg=self.colors['card_bg'],
            relief=tk.RAISED,
            bd=2,
            highlightbackground=cor,
            highlightthickness=3
        )
        
        # Título
        tk.Label(
            card,
            text=titulo,
            font=('Arial', 11, 'bold'),
            bg=self.colors['card_bg'],
            fg=self.colors['text_secondary']
        ).pack(pady=(10, 5))
        
        # Valor
        label_valor = tk.Label(
            card,
            text=valor,
            font=('Arial', 18, 'bold'),
            bg=self.colors['card_bg'],
            fg=cor
        )
        label_valor.pack(pady=(0, 10))
        
        # Guardar referência ao label para atualizar depois
        card.label_valor = label_valor
        
        return card
        
    def criar_conteudo_principal(self):
        """Cria o conteúdo principal com abas."""
        # Notebook (abas)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Aba 1: Dashboard Detalhado
        self.criar_aba_dashboard_detalhado()
        
        # Aba 2: Tabelas
        self.criar_aba_tabelas()
        
        # Aba 3: Gráficos Avançados
        self.criar_aba_graficos_avancados()
        
        # Aba 4: Análise Comparativa
        self.criar_aba_analise_comparativa()
        
    def criar_aba_dashboard_detalhado(self):
        """Cria aba com dashboard detalhado."""
        frame = tk.Frame(self.notebook, bg=self.colors['bg'])
        self.notebook.add(frame, text="📊 Dashboard")
        
        # Container para gráficos lado a lado
        container = tk.Frame(frame, bg=self.colors['bg'])
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Frame esquerdo: Top categorias
        frame_esq = tk.Frame(container, bg=self.colors['card_bg'], relief=tk.RAISED, bd=2)
        frame_esq.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)
        
        tk.Label(
            frame_esq,
            text="Top 5 Categorias por Valor",
            font=('Arial', 12, 'bold'),
            bg=self.colors['card_bg'],
            fg=self.colors['fg']
        ).pack(pady=10)
        
        self.canvas_top_categorias = tk.Frame(frame_esq, bg=self.colors['card_bg'])
        self.canvas_top_categorias.pack(fill=tk.BOTH, expand=True)
        
        # Frame direito: Distribuição
        frame_dir = tk.Frame(container, bg=self.colors['card_bg'], relief=tk.RAISED, bd=2)
        frame_dir.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5)
        
        tk.Label(
            frame_dir,
            text="Distribuição por Categoria",
            font=('Arial', 12, 'bold'),
            bg=self.colors['card_bg'],
            fg=self.colors['fg']
        ).pack(pady=10)
        
        self.canvas_distribuicao = tk.Frame(frame_dir, bg=self.colors['card_bg'])
        self.canvas_distribuicao.pack(fill=tk.BOTH, expand=True)
        
    def criar_aba_tabelas(self):
        """Cria aba com tabelas detalhadas."""
        frame = tk.Frame(self.notebook, bg=self.colors['bg'])
        self.notebook.add(frame, text="📋 Tabelas")
        
        # Frame de filtros
        frame_filtros = tk.Frame(frame, bg=self.colors['card_bg'], relief=tk.RAISED, bd=2)
        frame_filtros.pack(fill=tk.X, padx=10, pady=10)
        
        tk.Label(
            frame_filtros,
            text="Filtros:",
            font=('Arial', 10, 'bold'),
            bg=self.colors['card_bg'],
            fg=self.colors['fg']
        ).pack(side=tk.LEFT, padx=10)
        
        # Filtro por categoria
        tk.Label(
            frame_filtros,
            text="Categoria:",
            bg=self.colors['card_bg'],
            fg=self.colors['fg']
        ).pack(side=tk.LEFT, padx=5)
        
        self.combo_categoria = ttk.Combobox(
            frame_filtros,
            textvariable=self.filtro_categoria,
            state='readonly',
            width=20
        )
        self.combo_categoria.pack(side=tk.LEFT, padx=5)
        self.combo_categoria.bind('<<ComboboxSelected>>', lambda e: self.aplicar_filtros())
        
        # Botão limpar filtros
        btn_limpar = tk.Button(
            frame_filtros,
            text="🗑️ Limpar",
            command=self.limpar_filtros,
            bg=self.colors['danger'],
            fg='white',
            relief=tk.FLAT,
            padx=10,
            cursor='hand2'
        )
        btn_limpar.pack(side=tk.RIGHT, padx=10)
        
        # Sub-notebook para diferentes tabelas
        sub_notebook = ttk.Notebook(frame)
        sub_notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Tabela de Armazéns
        frame_armazens = self.criar_tabela_armazens()
        sub_notebook.add(frame_armazens, text="Por Armazém")
        
        # Tabela de Categorias
        frame_categorias = self.criar_tabela_categorias()
        sub_notebook.add(frame_categorias, text="Por Categoria")
        
    def criar_tabela_armazens(self):
        """Cria tabela de armazéns com scrollbar."""
        frame = tk.Frame(self.notebook, bg=self.colors['bg'])
        
        # Container para tree + scrollbar
        container = tk.Frame(frame, bg=self.colors['bg'])
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Scrollbars
        scrollbar_y = ttk.Scrollbar(container)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        
        scrollbar_x = ttk.Scrollbar(container, orient='horizontal')
        scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Treeview
        self.tree_armazens = ttk.Treeview(
            container,
            columns=('Armazém', 'Valor Total', 'Percentual', 'Itens'),
            show='headings',
            yscrollcommand=scrollbar_y.set,
            xscrollcommand=scrollbar_x.set
        )
        
        # Configurar colunas
        self.tree_armazens.heading('Armazém', text='Armazém', command=lambda: self.ordenar_coluna('Armazém'))
        self.tree_armazens.heading('Valor Total', text='Valor Total (R$)', command=lambda: self.ordenar_coluna('Valor Total'))
        self.tree_armazens.heading('Percentual', text='% do Total', command=lambda: self.ordenar_coluna('Percentual'))
        self.tree_armazens.heading('Itens', text='Qtd. Itens', command=lambda: self.ordenar_coluna('Itens'))
        
        self.tree_armazens.column('Armazém', width=150, anchor='center')
        self.tree_armazens.column('Valor Total', width=200, anchor='e')
        self.tree_armazens.column('Percentual', width=120, anchor='center')
        self.tree_armazens.column('Itens', width=120, anchor='center')
        
        self.tree_armazens.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar_y.config(command=self.tree_armazens.yview)
        scrollbar_x.config(command=self.tree_armazens.xview)
        
        # Cores alternadas nas linhas
        self.tree_armazens.tag_configure('oddrow', background='#f0f0f0')
        self.tree_armazens.tag_configure('evenrow', background='white')
        
        return frame
        
    def criar_tabela_categorias(self):
        """Cria tabela de categorias."""
        frame = tk.Frame(self.notebook, bg=self.colors['bg'])
        
        container = tk.Frame(frame, bg=self.colors['bg'])
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        scrollbar = ttk.Scrollbar(container)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree_categorias = ttk.Treeview(
            container,
            columns=('Categoria', 'Valor Total', 'Percentual', 'Status'),
            show='headings',
            yscrollcommand=scrollbar.set
        )
        
        self.tree_categorias.heading('Categoria', text='Categoria')
        self.tree_categorias.heading('Valor Total', text='Valor Total (R$)')
        self.tree_categorias.heading('Percentual', text='% do Total')
        self.tree_categorias.heading('Status', text='Status')
        
        self.tree_categorias.column('Categoria', width=200, anchor='w')
        self.tree_categorias.column('Valor Total', width=200, anchor='e')
        self.tree_categorias.column('Percentual', width=120, anchor='center')
        self.tree_categorias.column('Status', width=150, anchor='center')
        
        self.tree_categorias.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.tree_categorias.yview)
        
        return frame
        
    def criar_aba_graficos_avancados(self):
        """Cria aba com gráficos avançados."""
        frame = tk.Frame(self.notebook, bg=self.colors['bg'])
        self.notebook.add(frame, text="📈 Gráficos")
        
        self.frame_graficos = tk.Frame(frame, bg=self.colors['bg'])
        self.frame_graficos.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
    def criar_aba_analise_comparativa(self):
        """Cria aba com análise comparativa."""
        frame = tk.Frame(self.notebook, bg=self.colors['bg'])
        self.notebook.add(frame, text="🔍 Análise")
        
        tk.Label(
            frame,
            text="Análise Comparativa e Insights",
            font=('Arial', 16, 'bold'),
            bg=self.colors['bg'],
            fg=self.colors['fg']
        ).pack(pady=20)
        
        self.text_analise = tk.Text(
            frame,
            font=('Consolas', 10),
            bg=self.colors['card_bg'],
            fg=self.colors['fg'],
            wrap=tk.WORD,
            padx=20,
            pady=20
        )
        self.text_analise.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
    def criar_statusbar(self):
        """Cria barra de status."""
        self.statusbar = tk.Frame(self.root, bg=self.colors['card_bg'], relief=tk.SUNKEN, bd=1)
        self.statusbar.pack(side=tk.BOTTOM, fill=tk.X)
        
        self.label_status = tk.Label(
            self.statusbar,
            text="Pronto",
            bg=self.colors['card_bg'],
            fg=self.colors['fg'],
            anchor=tk.W,
            font=('Arial', 9)
        )
        self.label_status.pack(side=tk.LEFT, padx=10)
        
        self.label_arquivo = tk.Label(
            self.statusbar,
            text="Nenhum arquivo carregado",
            bg=self.colors['card_bg'],
            fg=self.colors['text_secondary'],
            font=('Arial', 9)
        )
        self.label_arquivo.pack(side=tk.RIGHT, padx=10)
        
    def configurar_atalhos(self):
        """Configura atalhos de teclado."""
        self.root.bind('<Control-o>', lambda e: self.carregar_arquivo())
        self.root.bind('<Control-O>', lambda e: self.carregar_arquivo())
        self.root.bind('<F5>', lambda e: self.recarregar_arquivo())
        self.root.bind('<Control-t>', lambda e: self.alternar_tema())
        self.root.bind('<Control-T>', lambda e: self.alternar_tema())
        self.root.bind('<Control-l>', lambda e: self.limpar_filtros())
        self.root.bind('<Control-L>', lambda e: self.limpar_filtros())
        self.root.bind('<Control-q>', lambda e: self.sair_aplicacao())
        self.root.bind('<Control-Q>', lambda e: self.sair_aplicacao())
        
    def carregar_arquivo(self, file_path=None):
        """Carrega arquivo Excel."""
        if not file_path:
            file_path = filedialog.askopenfilename(
                title="Selecione a planilha de estoque",
                filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
                initialdir="."
            )
            
        if not file_path:
            return
            
        try:
            self.atualizar_status("Carregando arquivo...")
            self.processar_dados(file_path)
            self.atualizar_interface()
            self.current_file = file_path
            self.config_manager.set("last_file", file_path)
            
            nome_arquivo = os.path.basename(file_path)
            self.label_arquivo.config(text=f"Arquivo: {nome_arquivo}")
            self.atualizar_status(f"Arquivo carregado: {nome_arquivo}")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar arquivo:\n{str(e)}")
            self.atualizar_status("Erro ao carregar arquivo")
            
    def recarregar_arquivo(self):
        """Recarrega o arquivo atual."""
        if self.current_file and os.path.exists(self.current_file):
            self.carregar_arquivo(self.current_file)
        else:
            messagebox.showwarning("Aviso", "Nenhum arquivo para recarregar")
            
    def processar_dados(self, file_path):
        """Processa dados do Excel (mesma lógica do script original)."""
        df = pd.read_excel(file_path)
        
        coluna_armazem = 'Local'
        coluna_valor = '(D)Custo Total'
        coluna_grupo = 'Grupo'
        armazens_para_excluir = [30, 39, 70, 71, 72, 80, 88]
        
        self.df_filtrado = df[~df[coluna_armazem].isin(armazens_para_excluir)]
        self.total_por_armazem = self.df_filtrado.groupby(coluna_armazem)[coluna_valor].sum()
        
        grupos_sobressalentes = [3005, 3013, 3017, 3024, 4002, 4004] + list(range(4006, 4037)) + list(range(4038, 4043))
        grupos_embalagens = list(range(5001, 5005))
        grupos_refratarios = [3003, 3004, 3006, 3007, 3008, 3009, 3010, 3015, 3018, 3019, 3025, 4044]
        
        categorias = {
            'Cal': [2001],
            'Ferroligas': [2002],
            'Carburantes': [2003],
            'Desoxidantes': [2004],
            'Eletrodos': [2005],
            'Lingoteiras': [3014],
            'Cilindros': [3011, 3012],
            'Sobressalentes': grupos_sobressalentes,
            'Uniformes': [4003],
            'Epi': [4037],
            'Embalagens': grupos_embalagens,
            'Gases': [3001, 4001],
            'Lubrificantes': [3022, 4005]
        }
        
        self.valores_categorias = {}
        estoque_filtrado = 0
        
        for nome, grupos in categorias.items():
            valor = self.df_filtrado[self.df_filtrado[coluna_grupo].isin(grupos)][coluna_valor].sum()
            self.valores_categorias[nome] = valor
            estoque_filtrado += valor
            
        filtro_refratarios = (self.df_filtrado[coluna_grupo].isin(grupos_refratarios)) & (self.df_filtrado[coluna_armazem] == 49)
        valor_refratarios = self.df_filtrado.loc[filtro_refratarios, coluna_valor].sum()
        self.valores_categorias['Refratarios'] = valor_refratarios
        
        self.valor_total = estoque_filtrado + valor_refratarios
        
    def atualizar_interface(self):
        """Atualiza toda a interface com os dados processados."""
        self.atualizar_kpis()
        self.atualizar_tabelas()
        self.atualizar_graficos()
        self.atualizar_analise()
        self.atualizar_filtros()
        
    def atualizar_kpis(self):
        """Atualiza os cards de KPIs."""
        self.cards['total'].label_valor.config(text=f"R$ {self.valor_total:,.2f}")
        self.cards['categorias'].label_valor.config(text=str(len(self.valores_categorias)))
        self.cards['armazens'].label_valor.config(text=str(len(self.total_por_armazem)))
        
        if len(self.total_por_armazem) > 0:
            maior_valor = self.total_por_armazem.max()
            self.cards['maior'].label_valor.config(text=f"R$ {maior_valor:,.2f}")
            
    def atualizar_tabelas(self):
        """Atualiza as tabelas."""
        # Limpar tabelas
        for item in self.tree_armazens.get_children():
            self.tree_armazens.delete(item)
        for item in self.tree_categorias.get_children():
            self.tree_categorias.delete(item)
            
        # Preencher tabela de armazéns
        for idx, (armazem, valor) in enumerate(self.total_por_armazem.items()):
            percentual = (valor / self.valor_total * 100) if self.valor_total > 0 else 0
            qtd_itens = len(self.df_filtrado[self.df_filtrado['Local'] == armazem])
            tag = 'evenrow' if idx % 2 == 0 else 'oddrow'
            self.tree_armazens.insert(
                '',
                'end',
                values=(f"Armazém {armazem}", f"R$ {valor:,.2f}", f"{percentual:.1f}%", qtd_itens),
                tags=(tag,)
            )
            
        # Preencher tabela de categorias
        for categoria, valor in sorted(self.valores_categorias.items(), key=lambda x: x[1], reverse=True):
            percentual = (valor / self.valor_total * 100) if self.valor_total > 0 else 0
            
            # Status baseado no percentual
            if percentual > 20:
                status = "🔴 Alto"
            elif percentual > 10:
                status = "🟡 Médio"
            else:
                status = "🟢 Baixo"
                
            self.tree_categorias.insert(
                '',
                'end',
                values=(categoria, f"R$ {valor:,.2f}", f"{percentual:.1f}%", status)
            )
            
    def atualizar_graficos(self):
        """Atualiza os gráficos."""
        # Limpar gráficos anteriores
        for widget in self.canvas_top_categorias.winfo_children():
            widget.destroy()
        for widget in self.canvas_distribuicao.winfo_children():
            widget.destroy()
        for widget in self.frame_graficos.winfo_children():
            widget.destroy()
            
        # Gráfico 1: Top 5 Categorias (barras horizontais)
        fig1 = Figure(figsize=(6, 4), dpi=100)
        ax1 = fig1.add_subplot(111)
        
        top_categorias = sorted(self.valores_categorias.items(), key=lambda x: x[1], reverse=True)[:5]
        categorias = [cat[0] for cat in top_categorias]
        valores = [cat[1] for cat in top_categorias]
        
        cores = ['#3498db', '#2ecc71', '#f39c12', '#e74c3c', '#9b59b6']
        ax1.barh(categorias, valores, color=cores)
        ax1.set_xlabel('Valor (R$)')
        ax1.set_title('Top 5 Categorias')
        ax1.grid(axis='x', alpha=0.3)
        fig1.tight_layout()
        
        canvas1 = FigureCanvasTkAgg(fig1, master=self.canvas_top_categorias)
        canvas1.draw()
        canvas1.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        
        # Gráfico 2: Pizza de distribuição
        fig2 = Figure(figsize=(6, 4), dpi=100)
        ax2 = fig2.add_subplot(111)
        
        labels = [cat[0] for cat in top_categorias]
        sizes = [cat[1] for cat in top_categorias]
        
        ax2.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90, colors=cores)
        ax2.set_title('Distribuição Top 5')
        fig2.tight_layout()
        
        canvas2 = FigureCanvasTkAgg(fig2, master=self.canvas_distribuicao)
        canvas2.draw()
        canvas2.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        
        # Gráfico 3: Gráfico completo na aba de gráficos
        fig3 = Figure(figsize=(14, 6), dpi=100)
        
        # Subplot 1: Todas as categorias
        ax3 = fig3.add_subplot(121)
        categorias_ordenadas = sorted(self.valores_categorias.items(), key=lambda x: x[1], reverse=True)
        cats = [c[0] for c in categorias_ordenadas]
        vals = [c[1] for c in categorias_ordenadas]
        
        ax3.bar(range(len(cats)), vals, color='steelblue')
        ax3.set_xticks(range(len(cats)))
        ax3.set_xticklabels(cats, rotation=45, ha='right')
        ax3.set_ylabel('Valor (R$)')
        ax3.set_title('Todas as Categorias')
        ax3.grid(axis='y', alpha=0.3)
        
        # Subplot 2: Top 10 Armazéns
        ax4 = fig3.add_subplot(122)
        top_armazens = self.total_por_armazem.nlargest(10)
        ax4.barh([f"Arm. {x}" for x in top_armazens.index], top_armazens.values, color='coral')
        ax4.set_xlabel('Valor (R$)')
        ax4.set_title('Top 10 Armazéns')
        ax4.grid(axis='x', alpha=0.3)
        
        fig3.tight_layout()
        
        canvas3 = FigureCanvasTkAgg(fig3, master=self.frame_graficos)
        canvas3.draw()
        canvas3.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        
    def atualizar_analise(self):
        """Atualiza a aba de análise com insights."""
        self.text_analise.delete('1.0', tk.END)
        
        analise = f"""
╔══════════════════════════════════════════════════════════════════╗
║           ANÁLISE DETALHADA DE ESTOQUE - {datetime.now().strftime('%d/%m/%Y %H:%M')}           ║
╚══════════════════════════════════════════════════════════════════╝

📊 RESUMO EXECUTIVO
{'='*70}
Valor Total do Estoque: R$ {self.valor_total:,.2f}
Número de Categorias: {len(self.valores_categorias)}
Número de Armazéns: {len(self.total_por_armazem)}

🏆 TOP 3 CATEGORIAS
{'='*70}
"""
        
        top3 = sorted(self.valores_categorias.items(), key=lambda x: x[1], reverse=True)[:3]
        for idx, (cat, val) in enumerate(top3, 1):
            perc = (val / self.valor_total * 100) if self.valor_total > 0 else 0
            analise += f"{idx}. {cat:20s} - R$ {val:15,.2f} ({perc:5.1f}%)\n"
            
        analise += f"\n🏭 TOP 3 ARMAZÉNS\n{'='*70}\n"
        top3_arm = self.total_por_armazem.nlargest(3)
        for idx, (arm, val) in enumerate(top3_arm.items(), 1):
            perc = (val / self.valor_total * 100) if self.valor_total > 0 else 0
            analise += f"{idx}. Armazém {arm:3d} - R$ {val:15,.2f} ({perc:5.1f}%)\n"
            
        analise += f"\n💡 INSIGHTS\n{'='*70}\n"
        
        # Concentração
        top3_total = sum([v for _, v in top3])
        concentracao = (top3_total / self.valor_total * 100) if self.valor_total > 0 else 0
        analise += f"• As top 3 categorias representam {concentracao:.1f}% do estoque total\n"
        
        # Categoria dominante
        if len(top3) > 0:
            cat_dom, val_dom = top3[0]
            perc_dom = (val_dom / self.valor_total * 100) if self.valor_total > 0 else 0
            analise += f"• '{cat_dom}' é a categoria dominante com {perc_dom:.1f}% do total\n"
            
        # Diversificação
        if len(self.valores_categorias) > 0:
            media = self.valor_total / len(self.valores_categorias)
            analise += f"• Valor médio por categoria: R$ {media:,.2f}\n"
            
        analise += f"\n📈 RECOMENDAÇÕES\n{'='*70}\n"
        analise += "• Revisar categorias com alta concentração de valor\n"
        analise += "• Avaliar necessidade de redistribuição entre armazéns\n"
        analise += "• Considerar políticas de estoque mínimo/máximo por categoria\n"
        
        self.text_analise.insert('1.0', analise)
        
    def atualizar_filtros(self):
        """Atualiza os combos de filtros."""
        categorias = ['Todas'] + sorted(list(self.valores_categorias.keys()))
        self.combo_categoria['values'] = categorias
        
    def aplicar_filtros(self):
        """Aplica filtros nas tabelas."""
        # Implementação básica - pode ser expandida
        busca = self.filtro_busca.get().lower()
        
        if busca:
            self.atualizar_status(f"Buscando: {busca}")
        else:
            self.atualizar_status("Pronto")
            
    def limpar_filtros(self):
        """Limpa todos os filtros."""
        self.filtro_categoria.set("Todas")
        self.filtro_armazem.set("Todos")
        self.filtro_busca.set("")
        self.atualizar_status("Filtros limpos")
        
    def ordenar_coluna(self, coluna):
        """Ordena tabela por coluna (placeholder)."""
        self.atualizar_status(f"Ordenando por: {coluna}")
        
    def exportar_relatorio(self, formato):
        """Exporta relatório em PDF ou Excel."""
        if not self.current_file:
            messagebox.showwarning("Aviso", "Carregue um arquivo primeiro")
            return
            
        try:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            
            if formato == "excel":
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    initialfile=f"relatorio_estoque_{timestamp}.xlsx"
                )
                
                if filename:
                    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                        # Sheet 1: Por Armazém
                        df_arm = pd.DataFrame({
                            'Armazém': [f"Armazém {x}" for x in self.total_por_armazem.index],
                            'Valor Total': self.total_por_armazem.values
                        })
                        df_arm.to_excel(writer, sheet_name='Por Armazém', index=False)
                        
                        # Sheet 2: Por Categoria
                        df_cat = pd.DataFrame({
                            'Categoria': list(self.valores_categorias.keys()),
                            'Valor Total': list(self.valores_categorias.values())
                        })
                        df_cat.to_excel(writer, sheet_name='Por Categoria', index=False)
                        
                    messagebox.showinfo("Sucesso", f"Relatório exportado:\n{filename}")
                    self.atualizar_status(f"Exportado: {os.path.basename(filename)}")
                    
            elif formato == "pdf":
                messagebox.showinfo("Info", "Exportação PDF requer biblioteca adicional (reportlab)\nImplementação futura")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar:\n{str(e)}")
            
    def alternar_tema(self):
        """Alterna entre tema claro e escuro."""
        self.theme = "dark" if self.theme == "light" else "light"
        self.colors = self.COLORS_DARK if self.theme == "dark" else self.COLORS_LIGHT
        self.config_manager.set("theme", self.theme)
        self.aplicar_tema()
        self.atualizar_status(f"Tema alterado: {self.theme}")
        
    def aplicar_tema(self):
        """Aplica o tema atual em todos os componentes."""
        self.root.configure(bg=self.colors['bg'])
        
        # Atualizar todos os frames e labels recursivamente
        def atualizar_widgets(widget):
            try:
                if isinstance(widget, (tk.Frame, tk.Label)):
                    widget.configure(bg=self.colors['bg'])
                if isinstance(widget, tk.Label):
                    widget.configure(fg=self.colors['fg'])
                if isinstance(widget, tk.Text):
                    widget.configure(bg=self.colors['card_bg'], fg=self.colors['fg'])
            except:
                pass
                
            for child in widget.winfo_children():
                atualizar_widgets(child)
                
        atualizar_widgets(self.root)
        
    def abrir_configuracoes(self):
        """Abre janela de configurações."""
        config_window = tk.Toplevel(self.root)
        config_window.title("Configurações")
        config_window.geometry("400x300")
        config_window.transient(self.root)
        config_window.grab_set()
        
        tk.Label(
            config_window,
            text="Configurações da Aplicação",
            font=('Arial', 14, 'bold')
        ).pack(pady=20)
        
        tk.Label(config_window, text="Funcionalidade em desenvolvimento...").pack(pady=10)
        
        tk.Button(
            config_window,
            text="Fechar",
            command=config_window.destroy,
            padx=20,
            pady=5
        ).pack(pady=20)
        
    def mostrar_sobre(self):
        """Mostra informações sobre a aplicação."""
        messagebox.showinfo(
            "Sobre",
            "Análise de Estoque PRO v2.0\n\n"
            "Desenvolvido por: Diego Bernardes & Yahiko\n"
            "Empresa: DBSolutions Lab\n\n"
            "Interface profissional com recursos avançados:\n"
            "• Tema claro/escuro\n"
            "• Filtros dinâmicos\n"
            "• Exportação PDF/Excel\n"
            "• Dashboard interativo\n"
            "• Análise de insights\n\n"
            "© 2026 DBSolutions Lab"
        )
        
    def mostrar_atalhos(self):
        """Mostra lista de atalhos de teclado."""
        atalhos = """
ATALHOS DE TECLADO

Ctrl+O      Abrir planilha
F5          Recarregar arquivo
Ctrl+T      Alternar tema
Ctrl+L      Limpar filtros
Ctrl+Q      Sair

Use o menu superior para mais opções!
        """
        messagebox.showinfo("Atalhos de Teclado", atalhos)
        
    def atualizar_status(self, mensagem):
        """Atualiza a barra de status."""
        self.label_status.config(text=mensagem)
        self.root.update_idletasks()
        
    def sair_aplicacao(self):
        """Sai da aplicação."""
        if messagebox.askokcancel("Sair", "Deseja realmente sair?"):
            # Salvar tamanho da janela
            geometry = self.root.geometry()
            size = geometry.split('+')[0]
            self.config_manager.set("window_size", size)
            
            self.root.quit()


def main():
    """Função principal."""
    root = tk.Tk()
    app = AnalisadorEstoquePRO(root)
    root.mainloop()


if __name__ == "__main__":
    main()
