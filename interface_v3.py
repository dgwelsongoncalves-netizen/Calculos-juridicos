import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from datetime import datetime
import subprocess
import sys
import os
import re
import json
import tempfile
import urllib.request
from pathlib import Path
import threading
import nash
import analytics_nash
import opcoes_sucumbencia as ops
import getpass

GITHUB_REPO = "dgwelsongoncalves-netizen/Calculos-juridicos"
# Campos que só valem no modo 4 (sucumbência do cliente); ficam desabilitados nos demais modos.
CAMPOS_SO_MODO_SUCUMBENCIA = (ops.CAMPO_DESFECHO, ops.CAMPO_REGRA, ops.CAMPO_JUROS_HONORARIOS,
                              ops.CAMPO_DATA_INTIMACAO, ops.CAMPO_MAJORACAO, ops.CAMPO_JG_CLIENTE)
# Campos que não se aplicam ao modo 4 e ficam travados nele. "Pagou em 15 dias" e "Juros sobre Custas"
# continuam editáveis: o art. 523 também incide contra a cliente, e os juros valem para as custas [ADVERSA].
CAMPOS_TRAVADOS_MODO_SUCUMBENCIA = ("Atuação", "Base Honorários")
ARQUIVO_RASCUNHO = Path.home() / ".nash_rascunho_auto.xlsx"
# Usuários do sistema operacional que veem a aba 7. Só oculta a aba: não é controle de acesso aos dados.
USUARIOS_DASHBOARD_ADMIN = ("darllen", "darllenwgoncalves", "seu_usuario_windows")


class NashDataEntryGUI:
    def aplicar_mascara_data(self, event):
        widget = event.widget
        texto_puro = ''.join(filter(str.isdigit, widget.get()))
        texto_puro = texto_puro[:8]

        texto_formatado = ""
        for i, digito in enumerate(texto_puro):
            if i in [2, 4]:
                texto_formatado += "/"
            texto_formatado += digito

        widget.delete(0, 'end')
        widget.insert(0, texto_formatado)

    def __init__(self, root):
        self.root = root
        versao_atual = getattr(nash, "__version__", "4.3.0")
        self.root.title(f"Nash System v{versao_atual} — Liquidação Judicial Assistida")
        self.root.geometry("1080x750")
        self.root.minsize(980, 680)

        self.vcmd_data = (self.root.register(self.validar_data), '%P')
        self.vcmd_cnj = (self.root.register(self.validar_cnj), '%P')

        self.opcoes_regras = [
            "R1 - TJMG + Juros de 1% a.m.",
            "R2 - Taxa Selic (critério único)",
            "R3 - TJMG + Juros 1% a.m. até 08/24; após, Selic",
            "R4 - TJMG + Juros 1% a.m. até 08/24; após, Lei 14.905/24",
            "R5 - Selic até 08/24; após, Lei 14.905/24 (Tema 1.368 STJ)",
            "R6 - Lei 14.905/24: IPCA + Taxa Legal",
            "R7 - TJMG CM + Taxa Legal Retroativa"
        ]

        self.opcoes_vencimento_acordo = [
            "1. Com Vencimento Antecipado (Conta Corrente / Art. 354 CC)",
            "2. Com Vencimento Antecipado (Abatimento Nominal na Quebra)",
            "3. Sem Vencimento Antecipado (Cobrar Parcela a Parcela na Aba 2)"
        ]

        self.opcoes_jg = ["Não", "Sim", "Sim (Superveniente)"]

        self.modo_calculo = tk.StringVar(value="SENTENCA")
        self.widgets_param = {}
        self.vars_param = {}
        self.vars_acordo = {}

        self._montar_layout_principal(versao_atual)
        self.aplicar_modo_calculo()

        self.root.after(200, self._tentar_restaurar_rascunho)
        self.root.after(1500, lambda: self.verificar_atualizacao_background(silencioso=True))
        # Envia à pasta de rede os registros que ficaram pendentes (ex.: rede fora do ar no último uso).
        self.root.after(4000, self._sincronizar_analytics_background)
        self.root.protocol("WM_DELETE_WINDOW", self.ao_fechar_janela)

    def validar_data(self, P):
        if not P:
            return True
        if len(P) > 10:
            return False
        return all(c.isdigit() or c == '/' for c in P)

    def validar_cnj(self, P):
        if not P:
            return True
        if len(P) > 25:
            return False
        return all(c.isdigit() or c in '.-' for c in P)

    def _montar_layout_principal(self, versao_atual):
        header = tk.Frame(self.root, bg="#1F3864", padx=14, pady=8)
        header.pack(fill="x", side="top")

        tk.Label(
            header,
            text=f"⚖️  NASH SYSTEM v{versao_atual} — Liquidação Judicial Assistida",
            bg="#1F3864", fg="white", font=("Arial", 12, "bold")
        ).pack(side="left")

        btn_update = tk.Button(
            header,
            text="🔄 Verificar Atualização",
            bg="#334155", fg="white", activebackground="#475569", activeforeground="white",
            relief="flat", font=("Arial", 8, "bold"), padx=8, pady=2,
            command=lambda: self.verificar_atualizacao_background(silencioso=False)
        )
        btn_update.pack(side="right", padx=(10, 0))

        tk.Button(
            header,
            text="🗂️ Pasta de Rede",
            bg="#334155", fg="white", activebackground="#475569", activeforeground="white",
            relief="flat", font=("Arial", 8, "bold"), padx=8, pady=2,
            command=self.configurar_pasta_rede
        ).pack(side="right", padx=(10, 0))

        self.lbl_rede = tk.Label(header, text="", bg="#1F3864", font=("Arial", 8, "bold"))
        self.lbl_rede.pack(side="right", padx=6)
        self._atualizar_status_rede()

        self.lbl_autosave = tk.Label(
            header,
            text="● Auto-Save Ativo",
            bg="#1F3864", fg="#86EFAC", font=("Arial", 9, "bold")
        )
        self.lbl_autosave.pack(side="right", padx=10)

        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill="both", expand=True)

        bottom_container = ttk.Frame(main_frame)
        bottom_container.pack(fill="x", side="bottom", pady=(6, 0))

        self.frame_resumo = tk.Frame(bottom_container, bg="#EFF6FF", highlightbackground="#2563EB", highlightthickness=1, padx=10, pady=6)
        self.frame_resumo.pack(fill="x", pady=(0, 8))

        tk.Label(
            self.frame_resumo,
            text="🔍 CONFERÊNCIA RÁPIDA EM TEMPO REAL ('CONTA DE PADARIA' ANTES DE EXPORTAR):",
            bg="#EFF6FF", fg="#1D4ED8", font=("Arial", 8, "bold")
        ).pack(anchor="w")

        self.lbl_resumo_valores = tk.Label(
            self.frame_resumo,
            text="Dívida Histórica: R$ 0,00   -->   (+) Custas Lançadas: R$ 0,00   -->   (-) Bloqueios/Depósitos: -R$ 0,00",
            bg="#EFF6FF", fg="#0F172A", font=("Arial", 9, "bold")
        )
        self.lbl_resumo_valores.pack(anchor="w", pady=(2, 0))

        action_frame = ttk.Frame(bottom_container)
        action_frame.pack(fill="x")

        ttk.Button(action_frame, text="📂 Importar Template Excel", command=self.importar_planilha).pack(side="left", padx=(0, 6))
        ttk.Button(action_frame, text="⚡ Calcular Direto de Planilha", command=self.calcular_direto_planilha).pack(side="left", padx=6)
        ttk.Button(action_frame, text="🧹 Limpar / Novo Cálculo", command=self.novo_calculo_limpo).pack(side="left", padx=6)

        self.btn_processar = tk.Button(
            action_frame,
            text="🚀 Gerar Template + Laudo PDF",
            bg="#16A34A", fg="white", activebackground="#15803D", activeforeground="white",
            font=("Arial", 9, "bold"), relief="flat", padx=14, pady=5,
            command=self.salvar_e_gerar
        )
        self.btn_processar.pack(side="right", padx=(6, 0))

        btn_so_template = tk.Button(
            action_frame,
            text="💾 Só Salvar Template (.xlsx)",
            bg="#0284C7", fg="white", activebackground="#0369A1", activeforeground="white",
            font=("Arial", 9, "bold"), relief="flat", padx=12, pady=5,
            command=self.salvar_apenas_template
        )
        btn_so_template.pack(side="right", padx=6)

        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill="both", expand=True)

        self.tab_parametros = ttk.Frame(self.notebook, padding=10)
        self.tab_danos = ttk.Frame(self.notebook, padding=10)
        self.tab_custas = ttk.Frame(self.notebook, padding=10)
        self.tab_deducoes = ttk.Frame(self.notebook, padding=10)
        self.tab_acordos = ttk.Frame(self.notebook, padding=10)
        self.tab_dashboard = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab_parametros, text=" 1. Tipo de Ação e Parâmetros ")
        self.notebook.add(self.tab_danos, text=" 2. Valores / Danos (0) ")
        self.notebook.add(self.tab_custas, text=" 3. Custas (0) ")
        self.notebook.add(self.tab_deducoes, text=" 4. Bloqueios / Depósitos (0) ")
        self.notebook.add(self.tab_acordos, text=" 5. Quebra de Acordo ")
        self.notebook.add(self.tab_dashboard, text=" 6. Visão Estratégica ")

        self.montar_aba_parametros()
        self.montar_aba_danos()
        self.montar_aba_custas()
        self.montar_aba_deducoes()
        self.montar_aba_acordos()
        self.montar_aba_dashboard()

        self.criar_aba_dashboard_restrita()

    def montar_aba_parametros(self):
        # Container com rolagem vertical para evitar cortes em telas menores ou com escala > 100%
        canvas = tk.Canvas(self.tab_parametros, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.tab_parametros, orient="vertical", command=canvas.yview)
        container = ttk.Frame(canvas)

        canvas_window = canvas.create_window((0, 0), window=container, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def _ajustar_scrollregion(event):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _ajustar_largura(event):
            canvas.itemconfig(canvas_window, width=event.width)

        container.bind("<Configure>", _ajustar_scrollregion)
        canvas.bind("<Configure>", _ajustar_largura)

        def _on_mousewheel(event):
            if event.num == 4:      # Linux scroll up
                canvas.yview_scroll(-1, "units")
            elif event.num == 5:    # Linux scroll down
                canvas.yview_scroll(1, "units")
            else:                   # Windows / macOS
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_wheel(event):
            canvas.bind_all("<MouseWheel>", _on_mousewheel)
            canvas.bind_all("<Button-4>", _on_mousewheel)
            canvas.bind_all("<Button-5>", _on_mousewheel)

        def _unbind_wheel(event):
            canvas.unbind_all("<MouseWheel>")
            canvas.unbind_all("<Button-4>")
            canvas.unbind_all("<Button-5>")

        canvas.bind("<Enter>", _bind_wheel)
        canvas.bind("<Leave>", _unbind_wheel)

        frame_modo = tk.LabelFrame(
            container,
            text=" PASSO 1 — Qual é a natureza deste cálculo? (Configura e bloqueia campos desnecessários automaticamente) ",
            font=("Arial", 9, "bold"), fg="#1F3864", padx=10, pady=4
        )
        frame_modo.pack(fill="x", pady=(0, 6))

        modos = [
            ("SENTENCA", "1. Cumprimento de Sentença (Condenação Judicial)", "Calcula Danos, Custas, Honorários Sucumbenciais e Multa Art. 523."),
            ("EXECUCAO_EXTRA", "2. Execução de Título Extrajudicial (Acordo / Contrato)", "Juros desde o vencimento + Hon. Art. 827 (Bloqueia Sentença/Trânsito/523)."),
            ("QUEBRA_ACORDO", "3. Quebra de Acordo Homologado (Cláusula Penal)", "Com ou sem vencimento antecipado, abate parcelas na Aba 5, inclui custas da Aba 3 e aplica multa."),
            (ops.MODO_SUCUMBENCIA, "4. Sucumbência do Cliente (Improcedência / Extinção)", "Polo ativo: honorários e custas devidos à parte adversa, custas perdidas e pedido não acolhido (informativo). Custas da adversa: [ADVERSA] na Aba 3.")
        ]

        for idx, (val_modo, titulo, subtitulo) in enumerate(modos):
            f_card = tk.Frame(frame_modo, bd=1, relief="groove", padx=8, pady=3)
            f_card.grid(row=0, column=idx, sticky="nsew", padx=5)
            frame_modo.columnconfigure(idx, weight=1)

            # Com quatro cartões, o título não cabe numa linha: o trecho entre parênteses vai para a linha de baixo.
            titulo_quebrado = titulo.replace(" (", "\n(", 1)
            rb = ttk.Radiobutton(
                f_card, text=titulo_quebrado, variable=self.modo_calculo, value=val_modo,
                command=self.aplicar_modo_calculo
            )
            rb.pack(anchor="w")
            tk.Label(f_card, text=subtitulo, fg="#475569", font=("Arial", 8), justify="left", wraplength=220).pack(anchor="w", pady=(2, 0))

        frame_cols = ttk.Frame(container)
        frame_cols.pack(fill="both", expand=True)
        frame_cols.columnconfigure(0, weight=1)
        frame_cols.columnconfigure(1, weight=1)

        frame_esq = tk.LabelFrame(
            frame_cols, text=" PASSO 2 — Identificação e Datas do Processo ",
            font=("Arial", 9, "bold"), fg="#1F3864", padx=10, pady=6
        )
        frame_esq.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        frame_dir = tk.LabelFrame(
            frame_cols, text=" PASSO 3 — Honorários, Custas e Cumprimento (Art. 523) ",
            font=("Arial", 9, "bold"), fg="#1F3864", padx=10, pady=6
        )
        frame_dir.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        campos_esquerda = [
            ("Processo", "Entry", "", "Número CNJ do Processo:"),
            ("Nome do Cliente", "Entry", "", "Nome do nosso Cliente:"),
            ("Parte Adversa", "Entry", "", "Nome da Parte Adversa:"),
            ("Atuação", "Combo", ["AUTOR", "RÉU"], "Nossa Atuação no Processo:"),
            ("Termo Inicial Juros", "Combo", ["Desembolso", "Citação", "Evento", "Propositura", "Trânsito em julgado"], "Juros de Mora contam a partir de:"),
            ("Data Propositura", "Entry", "", "Data da Propositura / Distribuição:"),
            ("Data da Citação", "Entry", "", "Data da Citação (se juros da citação):"),
            ("Data do Evento", "Entry", "", "Data do Evento Danoso (se Súm. 54):"),
            ("Data da Sentença", "Entry", "", "Data da Sentença:"),
            ("Data do Trânsito", "Entry", "", "Data do Trânsito em Julgado:"),
            ("Fazenda Pública", "Combo", ["Não", "Sim"], "Contra a Fazenda Pública (EC 113)?")
        ]

        campos_direita = [
            ("Base Honorários", "Combo", ["CONDENAÇÃO", "VALOR DA CAUSA"], "Base de Cálculo dos Honorários:"),
            ("Honorários Sucumbência (%)", "Entry", "10", "Percentual de Honorários (%):"),
            ("Honorários Fixos (R$)", "Entry", "", "Ou Honorários Fixos em R$ (opcional):"),
            ("Valor Causa Original", "Entry", "", "Valor da Causa Original (R$):"),
            ("Justiça Gratuita", "Combo", self.opcoes_jg, "Parte Adversa tem Justiça Gratuita?"),
            ("Data Concessão JG", "Entry", "", "↳ Data da Concessão (se Superveniente):"),
            ("Juros sobre Custas", "Combo", ["Não (Sem Juros)", "Sim (Após Trânsito)"], "Cobrar Juros de Mora sobre Custas?"),
            ("Pagamento Voluntário 15d", "Combo", ["Não se aplica", "Sim", "Não", "Parcial"], "Pagou em 15 dias (Multa Art. 523)?"),
            ("Valor Pagamento Parcial (R$)", "Entry", "", "Valor Pago Parcialmente no 523 (R$):"),
            # A data é necessária para abater o pagamento na data certa (art. 523, §2º, CPC).
            (nash.CAMPO_DATA_PAGAMENTO_PARCIAL, "Entry", "", "↳ Data do Pagamento Parcial (523):"),
            ("Proporção Honorários (%)", "Entry", "100%", "Proporção de Rateio Honorários (%):"),
            ("Proporção Custas (%)", "Entry", "100%", "Proporção de Rateio Custas (%):"),
            # Modo 4 (sucumbência do cliente). Na extinção parcial, a "Proporção Honorários" é a parcela
            # do valor da causa atribuível ao réu excluído.
            (ops.CAMPO_DESFECHO, "Combo", list(ops.OPCOES_DESFECHO), "Modo 4 — Desfecho:"),
            (ops.CAMPO_REGRA, "Combo", self.opcoes_regras, "↳ Regra de Atualização (Modo 4):"),
            (ops.CAMPO_JUROS_HONORARIOS, "Combo", list(ops.OPCOES_JUROS_HONORARIOS), "↳ Juros dos Honorários desde:"),
            (ops.CAMPO_DATA_INTIMACAO, "Entry", "", "↳ Data da Intimação p/ Pagamento:"),
            (ops.CAMPO_MAJORACAO, "Entry", "", "↳ Majoração Recursal (%) (art. 85, §11):"),
            (ops.CAMPO_JG_CLIENTE, "Combo", list(ops.OPCOES_JG_CLIENTE), "↳ Nosso Cliente tem Justiça Gratuita?")
        ]

        self._criar_campos_grade(frame_esq, campos_esquerda)
        self._criar_campos_grade(frame_dir, campos_direita)

        self.vars_param["Justiça Gratuita"].trace_add("write", self._toggle_data_jg)
        self._toggle_data_jg()
        self.vars_param["Pagamento Voluntário 15d"].trace_add("write", self._toggle_pagamento_parcial)
        self._toggle_pagamento_parcial()

        lbl_dica = tk.Label(
            frame_esq,
            text="💡 Dica: Em 'Desembolso', o Nash usa a data de cada item lançado na Aba 2 (ideal para Notas Fiscais ou Parcelas Vencidas).",
            fg="#1D4ED8", font=("Arial", 8, "italic"), wraplength=430, justify="left"
        )
        lbl_dica.grid(row=len(campos_esquerda), column=0, columnspan=2, sticky="w", pady=(6, 0))

    def _toggle_data_jg(self, *args):
        jg_val = self.vars_param.get("Justiça Gratuita", tk.StringVar()).get()
        if jg_val == "Sim (Superveniente)":
            self.widgets_param["Data Concessão JG"].config(state="normal")
        else:
            self.vars_param["Data Concessão JG"].set("")
            self.widgets_param["Data Concessão JG"].config(state="disabled")

    def _toggle_pagamento_parcial(self, *args):
        """Valor e data do pagamento parcial só ficam editáveis quando o 523 foi pago em parte."""
        ativo = (self.modo_calculo.get() != "EXECUCAO_EXTRA"
                 and self.vars_param["Pagamento Voluntário 15d"].get() == "Parcial")
        for chave in ("Valor Pagamento Parcial (R$)", nash.CAMPO_DATA_PAGAMENTO_PARCIAL):
            self.widgets_param[chave].config(state="normal" if ativo else "disabled")

    def _criar_campos_grade(self, parent, lista_campos):
        parent.columnconfigure(1, weight=1)
        for r_idx, (chave_interna, tipo, default, rotulo_amigavel) in enumerate(lista_campos):
            var = tk.StringVar()
            var.trace_add("write", lambda *args: self._ao_modificar_dados())
            self.vars_param[chave_interna] = var

            lbl = ttk.Label(parent, text=rotulo_amigavel)
            lbl.grid(row=r_idx, column=0, sticky="w", padx=4, pady=3)

            if tipo == "Entry":
                widget = ttk.Entry(parent, textvariable=var, width=26)
                if isinstance(default, str) and default:
                    var.set(default)

                if "Data" in rotulo_amigavel:
                    widget.config(validate="key", validatecommand=self.vcmd_data)
                    widget.bind('<KeyRelease>', self.aplicar_mascara_data)
                elif "CNJ" in rotulo_amigavel:
                    widget.config(validate="key", validatecommand=self.vcmd_cnj)
            else:
                widget = ttk.Combobox(parent, textvariable=var, values=default, state="readonly", width=24)
                if default:
                    var.set(default[0])

            widget.grid(row=r_idx, column=1, sticky="ew", padx=4, pady=3)
            self.widgets_param[chave_interna] = widget

    def aplicar_modo_calculo(self):
        modo = self.modo_calculo.get()
        if modo == "EXECUCAO_EXTRA":
            self.vars_param["Termo Inicial Juros"].set("Desembolso")
            self.vars_param["Data da Sentença"].set("")
            self.vars_param["Data do Trânsito"].set("")
            self.vars_param["Pagamento Voluntário 15d"].set("Não se aplica")
            self.vars_param["Valor Pagamento Parcial (R$)"].set("")
            self.vars_param[nash.CAMPO_DATA_PAGAMENTO_PARCIAL].set("")
            self.vars_param["Juros sobre Custas"].set("Não (Sem Juros)")

            self.widgets_param["Data da Sentença"].config(state="disabled")
            self.widgets_param["Data do Trânsito"].config(state="disabled")
            self.widgets_param["Pagamento Voluntário 15d"].config(state="disabled")
        else:
            self.widgets_param["Data da Sentença"].config(state="normal")
            self.widgets_param["Data do Trânsito"].config(state="normal")
            self.widgets_param["Pagamento Voluntário 15d"].config(state="readonly")
            if modo == "QUEBRA_ACORDO":
                self.notebook.select(self.tab_acordos)

        self._aplicar_campos_sucumbencia(modo == ops.MODO_SUCUMBENCIA)
        self._toggle_pagamento_parcial()
        self.atualizar_resumo_rapido()

    def _aplicar_campos_sucumbencia(self, ativo):
        """Modo 4: liga os campos próprios e trava os que não se aplicam (base dos honorários e atuação)."""
        for chave in CAMPOS_SO_MODO_SUCUMBENCIA:
            widget = self.widgets_param[chave]
            estado_ligado = "readonly" if isinstance(widget, ttk.Combobox) else "normal"
            widget.config(state=estado_ligado if ativo else "disabled")
        if ativo:
            # Só polo ativo; honorários sobre o valor da causa (art. 85, §2º, CPC).
            self.vars_param["Atuação"].set("AUTOR")
            self.vars_param["Base Honorários"].set("VALOR DA CAUSA")
        for chave in CAMPOS_TRAVADOS_MODO_SUCUMBENCIA:
            self.widgets_param[chave].config(state="disabled" if ativo else "readonly")

    def montar_aba_danos(self):
        f_inline = tk.LabelFrame(
            self.tab_danos,
            text=" ⚡ Inserção Rápida de Dano / Parcela Vencida (Preencha e aperte [Enter] — sem precisar abrir janelas!) ",
            font=("Arial", 9, "bold"), fg="#1D4ED8", padx=8, pady=6
        )
        f_inline.pack(fill="x", pady=(0, 8))

        self.in_dano_id = ttk.Entry(f_inline, width=16)
        self.in_dano_desc = ttk.Entry(f_inline, width=22)
        self.in_dano_data = ttk.Entry(f_inline, width=12, validate="key", validatecommand=self.vcmd_data)
        self.in_dano_data.bind('<KeyRelease>', self.aplicar_mascara_data)
        self.in_dano_val = ttk.Entry(f_inline, width=13)
        self.in_dano_regra = ttk.Combobox(f_inline, values=self.opcoes_regras, state="readonly", width=44)
        self.in_dano_regra.current(0)

        campos_in = [
            ("ID / Evento:", self.in_dano_id),
            ("Descrição (Ex: Nota):", self.in_dano_desc),
            ("Data (DD/MM/AAAA):", self.in_dano_data),
            ("Valor (R$):", self.in_dano_val),
            ("Regra de Correção:", self.in_dano_regra)
        ]
        for idx, (rot, w) in enumerate(campos_in):
            tk.Label(f_inline, text=rot, font=("Arial", 8, "bold")).grid(row=0, column=idx, sticky="w", padx=4)
            w.grid(row=1, column=idx, sticky="ew", padx=4, pady=2)
            w.bind("<Return>", lambda e: self.adicionar_inline_dano())

        btn_inc = tk.Button(
            f_inline, text="➕ Incluir [Enter]", bg="#16A34A", fg="white",
            font=("Arial", 8, "bold"), relief="flat", padx=10, pady=3,
            command=self.adicionar_inline_dano
        )
        btn_inc.grid(row=1, column=len(campos_in), padx=6, pady=2)

        frame_botoes = ttk.Frame(self.tab_danos)
        frame_botoes.pack(fill="x", pady=(0, 6))

        ttk.Button(frame_botoes, text="➕ Completo (Com Pedido/Data Juros)", command=lambda: self.popup_generico('danos')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="✏️ Editar Selecionado", command=lambda: self.editar_selecionado('danos')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="🗑️ Remover", command=lambda: self.remover_selecionado('danos')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="📋 Colar do Excel", command=lambda: self.colar_do_excel('danos')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="🧹 Limpar Aba", command=lambda: self.limpar_tree('danos')).pack(side="left", padx=3)

        colunas = ('id', 'descricao', 'data_desembolso', 'valor', 'regra', 'data_juros', 'valor_pedido', 'data_pedido')
        self.tree_danos = ttk.Treeview(self.tab_danos, columns=colunas, show='headings', height=11)
        titulos = ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico', 'Regra', 'Data Juros', 'Valor Ped. Inicial', 'Data do Pedido']
        for col, titulo in zip(colunas, titulos):
            self.tree_danos.heading(col, text=titulo)
            self.tree_danos.column(col, width=105, anchor="center")
        self.tree_danos.column('descricao', width=230, anchor="w")
        self.tree_danos.bind("<Double-1>", lambda e: self.editar_selecionado('danos'))

        scroll_y = ttk.Scrollbar(self.tab_danos, orient="vertical", command=self.tree_danos.yview)
        self.tree_danos.configure(yscrollcommand=scroll_y.set)
        scroll_y.pack(side="right", fill="y")
        self.tree_danos.pack(fill="both", expand=True)

    def adicionar_inline_dano(self):
        desc = self.in_dano_desc.get().strip()
        data = self.in_dano_data.get().strip()
        val = self.in_dano_val.get().strip()
        if not desc or not data or not val:
            messagebox.showwarning("Campos Obrigatórios", "Preencha Descrição, Data e Valor para incluir o item.")
            return
        regra = self.in_dano_regra.get().split(" - ")[0].strip()
        self.tree_danos.insert('', 'end', values=(
            self.in_dano_id.get().strip(), desc, data, val, regra, "", "", ""
        ))
        self.in_dano_id.delete(0, 'end')
        self.in_dano_desc.delete(0, 'end')
        self.in_dano_data.delete(0, 'end')
        self.in_dano_val.delete(0, 'end')
        self.in_dano_id.focus_set()
        self._ao_modificar_dados()

    def montar_aba_custas(self):
        f_inline = tk.LabelFrame(
            self.tab_custas,
            text=" ⚡ Inserção Rápida de Custa Processual — Inclusive Custas Pós-Acordo (Digite e pressione [Enter]) ",
            font=("Arial", 9, "bold"), fg="#1D4ED8", padx=8, pady=6
        )
        f_inline.pack(fill="x", pady=(0, 8))

        self.in_custa_id = ttk.Entry(f_inline, width=22)
        self.in_custa_desc = ttk.Entry(f_inline, width=32)
        self.in_custa_data = ttk.Entry(f_inline, width=12, validate="key", validatecommand=self.vcmd_data)
        self.in_custa_data.bind('<KeyRelease>', self.aplicar_mascara_data)
        self.in_custa_val = ttk.Entry(f_inline, width=12)

        campos_c = [
            ("ID / Evento PJe:", self.in_custa_id),
            ("Descrição da Despesa:", self.in_custa_desc),
            ("Data Pagamento:", self.in_custa_data),
            ("Valor Pago (R$):", self.in_custa_val)
        ]
        for idx, (rot, w) in enumerate(campos_c):
            tk.Label(f_inline, text=rot, font=("Arial", 8, "bold")).grid(row=0, column=idx, sticky="w", padx=4)
            w.grid(row=1, column=idx, sticky="ew", padx=4, pady=2)
            w.bind("<Return>", lambda e: self.adicionar_inline_custa())

        # BOTÃO SUNK COST AQUI
        self.var_sunk_cost = tk.BooleanVar()
        chk_sunk = tk.Checkbutton(
            f_inline, 
            text="Sunk Cost\n(ex: recurso improvido, custas apelante)", 
            variable=self.var_sunk_cost, 
            fg="#DC2626", font=("Arial", 8, "bold")
        )
        chk_sunk.grid(row=1, column=len(campos_c), padx=6, sticky="w")

        btn_inc = tk.Button(
            f_inline, text="➕ Incluir [Enter]", bg="#16A34A", fg="white",
            font=("Arial", 8, "bold"), relief="flat", padx=10, pady=3,
            command=self.adicionar_inline_custa
        )
        btn_inc.grid(row=1, column=len(campos_c)+1, padx=6, pady=2)

        frame_botoes = ttk.Frame(self.tab_custas)
        frame_botoes.pack(fill="x", pady=(0, 6))

        ttk.Button(frame_botoes, text="✏️ Editar Selecionada", command=lambda: self.editar_selecionado('custas')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="🗑️ Remover", command=lambda: self.remover_selecionado('custas')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="📋 Colar do Excel", command=lambda: self.colar_do_excel('custas')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="🧹 Limpar Aba", command=lambda: self.limpar_tree('custas')).pack(side="left", padx=3)

        colunas = ('id', 'descricao', 'data_desembolso', 'valor')
        self.tree_custas = ttk.Treeview(self.tab_custas, columns=colunas, show='headings', height=11)
        titulos = ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico']
        for col, titulo in zip(colunas, titulos):
            self.tree_custas.heading(col, text=titulo)
            self.tree_custas.column(col, width=150, anchor="center")
        self.tree_custas.column('descricao', width=360, anchor="w")
        self.tree_custas.bind("<Double-1>", lambda e: self.editar_selecionado('custas'))

        scroll_y = ttk.Scrollbar(self.tab_custas, orient="vertical", command=self.tree_custas.yview)
        self.tree_custas.configure(yscrollcommand=scroll_y.set)
        scroll_y.pack(side="right", fill="y")
        self.tree_custas.pack(fill="both", expand=True)

    def adicionar_inline_custa(self):
        desc = self.in_custa_desc.get().strip()
        data = self.in_custa_data.get().strip()
        val = self.in_custa_val.get().strip()
        if not data or not val:
            messagebox.showwarning("Campos Obrigatórios", "Preencha a Data e o Valor da custa processual.")
            return

        desc_final = desc or "Custa Processual"
        
        # AQUI A MAGIA: Adiciona a tag [SUNK] se o botão estiver marcado
        if self.var_sunk_cost.get():
            desc_final += " [SUNK]"

        self.tree_custas.insert('', 'end', values=(
            self.in_custa_id.get().strip(), desc_final, data, val
        ))
        
        # Limpa os campos e desmarca o botãozinho
        self.in_custa_id.delete(0, 'end')
        self.in_custa_desc.delete(0, 'end')
        self.in_custa_data.delete(0, 'end')
        self.in_custa_val.delete(0, 'end')
        self.var_sunk_cost.set(False)
        self.in_custa_id.focus_set()
        self._ao_modificar_dados()

    def adicionar_inline_custa(self):
        desc = self.in_custa_desc.get().strip()
        data = self.in_custa_data.get().strip()
        val = self.in_custa_val.get().strip()
        
        if not data or not val:
            messagebox.showwarning("Campos Obrigatórios", "Preencha a Data e o Valor da custa processual.")
            return

        desc_final = desc or "Custa Processual"
        
        # AQUI A MAGIA: O sistema lê o botãozinho e injeta a tag sozinho
        if hasattr(self, 'var_sunk_cost') and self.var_sunk_cost.get():
            desc_final += " [SUNK]"

        self.tree_custas.insert('', 'end', values=(
            self.in_custa_id.get().strip(), desc_final, data, val
        ))
        
        # Limpa os campos e desmarca o botão automaticamente para a próxima custa
        self.in_custa_id.delete(0, 'end')
        self.in_custa_desc.delete(0, 'end')
        self.in_custa_data.delete(0, 'end')
        self.in_custa_val.delete(0, 'end')
        
        if hasattr(self, 'var_sunk_cost'):
            self.var_sunk_cost.set(False)
            
        self.in_custa_id.focus_set()
        self._ao_modificar_dados()

    def montar_aba_deducoes(self):
        f_inline = tk.LabelFrame(
            self.tab_deducoes,
            text=" ⚡ Inserção Rápida de Bloqueio Sisbajud / Depósito Judicial (Digite e pressione [Enter]) ",
            font=("Arial", 9, "bold"), fg="#1D4ED8", padx=8, pady=6
        )
        f_inline.pack(fill="x", pady=(0, 8))

        self.in_ded_id = ttk.Entry(f_inline, width=35)
        self.in_ded_data = ttk.Entry(f_inline, width=18, validate="key", validatecommand=self.vcmd_data)
        self.in_ded_data.bind('<KeyRelease>', self.aplicar_mascara_data)
        self.in_ded_val = ttk.Entry(f_inline, width=18)

        campos_d = [
            ("ID / Origem (Ex: Evento 128, SISBAJUD1):", self.in_ded_id),
            ("Data do Bloqueio / Depósito:", self.in_ded_data),
            ("Valor Bloqueado / Depositado (R$):", self.in_ded_val)
        ]
        for idx, (rot, w) in enumerate(campos_d):
            tk.Label(f_inline, text=rot, font=("Arial", 8, "bold")).grid(row=0, column=idx, sticky="w", padx=4)
            w.grid(row=1, column=idx, sticky="ew", padx=4, pady=2)
            w.bind("<Return>", lambda e: self.adicionar_inline_deducao())

        btn_inc = tk.Button(
            f_inline, text="➕ Incluir [Enter]", bg="#16A34A", fg="white",
            font=("Arial", 8, "bold"), relief="flat", padx=10, pady=3,
            command=self.adicionar_inline_deducao
        )
        btn_inc.grid(row=1, column=len(campos_d), padx=6, pady=2)

        frame_botoes = ttk.Frame(self.tab_deducoes)
        frame_botoes.pack(fill="x", pady=(0, 6))

        ttk.Button(frame_botoes, text="✏️ Editar Selecionado", command=lambda: self.editar_selecionado('deducoes')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="🗑️ Remover", command=lambda: self.remover_selecionado('deducoes')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="📋 Colar do Excel", command=lambda: self.colar_do_excel('deducoes')).pack(side="left", padx=3)
        ttk.Button(frame_botoes, text="🧹 Limpar Aba", command=lambda: self.limpar_tree('deducoes')).pack(side="left", padx=3)

        colunas = ('id', 'data_bloqueio', 'valor')
        self.tree_deducoes = ttk.Treeview(self.tab_deducoes, columns=colunas, show='headings', height=11)
        titulos = ['ID / Evento / Origem', 'Data do Bloqueio/Depósito', 'Valor (R$)']
        for col, titulo in zip(colunas, titulos):
            self.tree_deducoes.heading(col, text=titulo)
            self.tree_deducoes.column(col, width=200, anchor="center")
        self.tree_deducoes.column('id', width=400, anchor="w")
        self.tree_deducoes.bind("<Double-1>", lambda e: self.editar_selecionado('deducoes'))

        scroll_y = ttk.Scrollbar(self.tab_deducoes, orient="vertical", command=self.tree_deducoes.yview)
        self.tree_deducoes.configure(yscrollcommand=scroll_y.set)
        scroll_y.pack(side="right", fill="y")
        self.tree_deducoes.pack(fill="both", expand=True)

    def adicionar_inline_deducao(self):
        data = self.in_ded_data.get().strip()
        val = self.in_ded_val.get().strip()
        if not data or not val:
            messagebox.showwarning("Campos Obrigatórios", "Preencha a Data e o Valor do bloqueio/depósito.")
            return
        self.tree_deducoes.insert('', 'end', values=(
            self.in_ded_id.get().strip() or "Bloqueio/Depósito", data, val
        ))
        self.in_ded_id.delete(0, 'end')
        self.in_ded_data.delete(0, 'end')
        self.in_ded_val.delete(0, 'end')
        self.in_ded_id.focus_set()
        self._ao_modificar_dados()

    def montar_aba_acordos(self):
        frame_params = tk.LabelFrame(
            self.tab_acordos,
            text=" 📝 Parâmetros da Quebra de Acordo (Com / Sem Vencimento Antecipado e Imputação Art. 354 CC) ",
            font=("Arial", 10, "bold"), fg="#1F3864", padx=10, pady=8
        )
        frame_params.pack(fill="x", pady=(0, 8))

        var_mod = tk.StringVar()
        var_mod.trace_add("write", lambda *args: self._ao_modificar_dados())
        self.vars_acordo["Modalidade de Vencimento"] = var_mod
        ttk.Label(frame_params, text="Modalidade de Vencimento:").grid(row=0, column=0, sticky="w", padx=8, pady=5)
        cb_mod = ttk.Combobox(frame_params, textvariable=var_mod, values=self.opcoes_vencimento_acordo, state="readonly", width=64)
        cb_mod.current(0)
        cb_mod.grid(row=0, column=1, columnspan=3, sticky="w", padx=8, pady=5)

        campos_acordo = [
            ("Regra de Atualização Pós-Quebra", "Combo", self.opcoes_regras),
            ("Base da Multa Contratual", "Combo", ["1. Sobre o Saldo Atualizado (Padrão)", "2. Sobre o Valor Original Confessado"]),
            ("Base dos Honorários", "Combo", ["1. Sobre o Saldo Atualizado (Padrão)", "2. Sobre o Valor Original Confessado"]),
            ("Data do Acordo Original", "Entry", ""),
            ("Data do Inadimplemento", "Entry", ""),
            ("Valor Original Confessado (Sem Desconto)", "Entry", ""),
            ("Valor do Desconto (A Reverter)", "Entry", ""),
            ("Multa Moratória Contratual (%)", "Entry", "20"),
            ("Honorários de Retomada/Execução (%)", "Entry", "20")
        ]

        row = 1
        col = 0
        for nome, tipo, default in campos_acordo:
            var = tk.StringVar()
            var.trace_add("write", lambda *args: self._ao_modificar_dados())
            self.vars_acordo[nome] = var
            lbl = ttk.Label(frame_params, text=f"{nome}:")
            lbl.grid(row=row, column=col, sticky="w", padx=8, pady=4)

            if tipo == "Entry":
                widget = ttk.Entry(frame_params, textvariable=var, width=28)
                if isinstance(default, str) and default:
                    var.set(default)
                if "Data" in nome:
                    widget.config(validate="key", validatecommand=self.vcmd_data)
                    widget.bind('<KeyRelease>', self.aplicar_mascara_data)
            elif tipo == "Combo":
                widget = ttk.Combobox(frame_params, textvariable=var, values=default, state="readonly", width=36)
                widget.current(0)

            widget.grid(row=row, column=col+1, sticky="w", padx=8, pady=4)
            col += 2
            if col > 2:
                col = 0
                row += 1

        lbl_info_acordo = tk.Label(
            frame_params,
            text="💡 Dica: Na opção '1. Com Vencimento Antecipado (Conta Corrente / Art. 354 CC)', informe a Data do Acordo Original para corrigir e aplicar juros mês a mês abatendo cada parcela na data do pagamento. As custas pós-acordo lançadas na Aba 3 serão incluídas automaticamente!",
            fg="#1D4ED8", font=("Arial", 8, "italic"), wraplength=960, justify="left"
        )
        lbl_info_acordo.grid(row=row+1, column=0, columnspan=4, sticky="w", padx=8, pady=(4, 0))

        frame_pagas = tk.LabelFrame(self.tab_acordos, text=" 💸 Parcelas Pagas (A Abater do Saldo) ", font=("Arial", 10, "bold"), padx=10, pady=5)
        frame_pagas.pack(fill="both", expand=True)

        frame_botoes_ac = ttk.Frame(frame_pagas)
        frame_botoes_ac.pack(fill="x", pady=(0, 5))
        ttk.Button(frame_botoes_ac, text="➕ Adicionar Parcela Paga", command=lambda: self.popup_generico('acordo_pagas')).pack(side="left", padx=5)
        ttk.Button(frame_botoes_ac, text="✏️ Editar", command=lambda: self.editar_selecionado('acordo_pagas')).pack(side="left", padx=5)
        ttk.Button(frame_botoes_ac, text="🗑️ Remover", command=lambda: self.remover_selecionado('acordo_pagas')).pack(side="left", padx=5)
        ttk.Button(frame_botoes_ac, text="📋 Colar do Excel", command=lambda: self.colar_do_excel('acordo_pagas')).pack(side="left", padx=5)
        ttk.Button(frame_botoes_ac, text="🧹 Limpar Aba", command=lambda: self.limpar_tree('acordo_pagas')).pack(side="left", padx=5)

        colunas_ac = ('id', 'data_pagamento', 'valor')
        self.tree_acordo_pagas = ttk.Treeview(frame_pagas, columns=colunas_ac, show='headings', height=6)
        titulos_ac = ['Identificação / Parcela', 'Data do Pagamento', 'Valor Pago (R$)']
        for col, titulo in zip(colunas_ac, titulos_ac):
            self.tree_acordo_pagas.heading(col, text=titulo)
            self.tree_acordo_pagas.column(col, width=200, anchor="center")
        self.tree_acordo_pagas.column('id', width=400, anchor="w")
        self.tree_acordo_pagas.bind("<Double-1>", lambda e: self.editar_selecionado('acordo_pagas'))

        scroll_y_ac = ttk.Scrollbar(frame_pagas, orient="vertical", command=self.tree_acordo_pagas.yview)
        self.tree_acordo_pagas.configure(yscrollcommand=scroll_y_ac.set)
        scroll_y_ac.pack(side="right", fill="y")
        self.tree_acordo_pagas.pack(fill="both", expand=True)

    def montar_aba_dashboard(self):
        frame_header = ttk.Frame(self.tab_dashboard)
        frame_header.pack(fill="x", pady=10)
        ttk.Label(frame_header, text="Viabilidade Financeira da Ação", font=("Arial", 14, "bold")).pack(side="left", padx=10)
        ttk.Button(frame_header, text="🔄 Atualizar Gráfico", command=self.atualizar_dashboard).pack(side="right", padx=10)

        self.frame_grafico = ttk.Frame(self.tab_dashboard)
        self.frame_grafico.pack(fill="both", expand=True, pady=20)

        self.canvas_pizza = tk.Canvas(self.frame_grafico, width=300, height=300, bg="#f0f0f0", highlightthickness=0)
        self.canvas_pizza.pack(side="left", padx=30)

        frame_status = ttk.Frame(self.frame_grafico)
        frame_status.pack(side="left", fill="both", expand=True, padx=20)

        self.lbl_status = tk.Label(frame_status, text="Aguardando dados...", font=("Arial", 16, "bold"))
        self.lbl_status.pack(anchor="w", pady=(20, 10))

        self.lbl_detalhes = tk.Label(frame_status, text="", font=("Arial", 12), justify="left")
        self.lbl_detalhes.pack(anchor="w")

    def _parse_moeda_ui(self, val):
        return nash.limpar_moeda(val)

    def _ao_modificar_dados(self):
        if hasattr(self, "_timer_resumo") and self._timer_resumo:
            self.root.after_cancel(self._timer_resumo)
        self._timer_resumo = self.root.after(250, self.atualizar_resumo_rapido)

    def _calcular_metricas_atuais(self):
        soma_danos = sum(
            self._parse_moeda_ui(self.tree_danos.item(i, 'values')[3])
            for i in self.tree_danos.get_children()
            if len(self.tree_danos.item(i, 'values')) > 3
        ) if hasattr(self, 'tree_danos') else 0.0

        soma_ded = sum(
            self._parse_moeda_ui(self.tree_deducoes.item(i, 'values')[2])
            for i in self.tree_deducoes.get_children()
            if len(self.tree_deducoes.item(i, 'values')) > 2
        ) if hasattr(self, 'tree_deducoes') else 0.0

        soma_pagas_acordo = sum(
            self._parse_moeda_ui(self.tree_acordo_pagas.item(i, 'values')[2])
            for i in self.tree_acordo_pagas.get_children()
            if len(self.tree_acordo_pagas.item(i, 'values')) > 2
        ) if hasattr(self, 'tree_acordo_pagas') else 0.0

        jg_status = self.vars_param.get("Justiça Gratuita", tk.StringVar()).get()
        dt_concessao_str = self.vars_param.get("Data Concessão JG", tk.StringVar()).get().strip()
        dt_concessao = None
        if dt_concessao_str and jg_status == "Sim (Superveniente)":
            try:
                dt_concessao = datetime.strptime(dt_concessao_str, "%d/%m/%Y")
            except Exception:
                pass

        soma_custas_recuperaveis = 0.0
        soma_sunk_cost = 0.0
        # Parte do sunk cost que o motor ainda inclui nas custas exigíveis (JG superveniente).
        # As linhas [SUNK] e a JG "Sim" o motor já exclui; não podem ser descontadas de novo.
        soma_sunk_superveniente = 0.0

        if hasattr(self, 'tree_custas'):
            for i in self.tree_custas.get_children():
                vals = self.tree_custas.item(i, 'values')
                if len(vals) > 3:
                    valor_c = self._parse_moeda_ui(vals[3])
                    desc_c = vals[1]
                    data_c_str = vals[2]

                    if jg_status == "Sim":
                        soma_sunk_cost += valor_c
                    elif "[SUNK]" in desc_c.upper():
                        soma_sunk_cost += valor_c
                    elif jg_status == "Sim (Superveniente)" and dt_concessao:
                        try:
                            dt_custa = datetime.strptime(data_c_str, "%d/%m/%Y")
                            if dt_custa >= dt_concessao:
                                soma_sunk_cost += valor_c
                                soma_sunk_superveniente += valor_c
                            else:
                                soma_custas_recuperaveis += valor_c
                        except Exception:
                            soma_custas_recuperaveis += valor_c
                    else:
                        soma_custas_recuperaveis += valor_c

        modo = self.modo_calculo.get()
        if modo == "QUEBRA_ACORDO":
            modalidade_venc = self.vars_acordo.get("Modalidade de Vencimento", tk.StringVar()).get()
            base_multa_UI = self.vars_acordo.get("Base da Multa Contratual", tk.StringVar()).get()
            base_hon_UI = self.vars_acordo.get("Base dos Honorários", tk.StringVar()).get()
            val_conf = self._parse_moeda_ui(self.vars_acordo.get("Valor Original Confessado (Sem Desconto)", tk.StringVar()).get())
            multa_pct = self._parse_moeda_ui(self.vars_acordo.get("Multa Moratória Contratual (%)", tk.StringVar()).get())
            hon_pct = self._parse_moeda_ui(self.vars_acordo.get("Honorários de Retomada/Execução (%)", tk.StringVar()).get())

            if modalidade_venc.startswith("3.") and soma_danos > 0:
                base_liquida = max(0.0, soma_danos - soma_pagas_acordo)
            else:
                base_liquida = max(0.0, val_conf - soma_pagas_acordo) if val_conf > 0 else soma_danos

            # Lógica flexível da multa
            if base_multa_UI and base_multa_UI.startswith("2"):
                valor_multa = round(val_conf * (multa_pct / 100.0), 2)
            else:
                valor_multa = round(base_liquida * (multa_pct / 100.0), 2)

            # Lógica flexível dos honorários
            if base_hon_UI and base_hon_UI.startswith("2"):
                honorarios_estimados = round(val_conf * (hon_pct / 100.0), 2)
            else:
                honorarios_estimados = round(base_liquida * (hon_pct / 100.0), 2)

            # Estimativa: os bloqueios da Aba 4 abatem a dívida (o motor imputa na data, art. 354 CC).
            credito_principal = max(0.0, round(base_liquida + valor_multa - soma_ded, 2))
            perc_hon_str = f"{hon_pct:g}%"
            base_hon_str = "QUEBRA DE ACORDO"
        elif modo == ops.MODO_SUCUMBENCIA:
            # Estimativa simples (sem atualização) do que a cliente deve à parte adversa. O cálculo
            # atualizado é feito pelo motor (sucumbencia.py).
            credito_principal = 0.0
            hon_fixo = self._parse_moeda_ui(self.vars_param.get("Honorários Fixos (R$)", tk.StringVar()).get())
            hon_pct = (self._parse_moeda_ui(self.vars_param.get("Honorários Sucumbência (%)", tk.StringVar()).get())
                       + self._parse_moeda_ui(self.vars_param.get(ops.CAMPO_MAJORACAO, tk.StringVar()).get()))
            val_causa = self._parse_moeda_ui(self.vars_param.get("Valor Causa Original", tk.StringVar()).get())
            prop_hon = self._parse_moeda_ui(self.vars_param.get("Proporção Honorários (%)", tk.StringVar()).get().replace("%", "")) or 100.0
            if hon_fixo > 0:
                honorarios_estimados, perc_hon_str = hon_fixo, "Fixos"
            else:
                honorarios_estimados = round(val_causa * (hon_pct / 100.0) * (prop_hon / 100.0), 2)
                perc_hon_str = f"{hon_pct:g}%"
            base_hon_str = "SUCUMBÊNCIA DO CLIENTE"
        else:
            credito_principal = max(0.0, soma_danos - soma_ded)
            hon_fixo = self._parse_moeda_ui(self.vars_param.get("Honorários Fixos (R$)", tk.StringVar()).get())
            hon_pct = self._parse_moeda_ui(self.vars_param.get("Honorários Sucumbência (%)", tk.StringVar()).get())
            base_hon_str = self.vars_param.get("Base Honorários", tk.StringVar()).get() or "CONDENAÇÃO"
            val_causa = self._parse_moeda_ui(self.vars_param.get("Valor Causa Original", tk.StringVar()).get())

            if hon_fixo > 0:
                honorarios_estimados = hon_fixo
                perc_hon_str = "Fixos"
            else:
                base_calc_hon = val_causa if (base_hon_str == "VALOR DA CAUSA" and val_causa > 0) else credito_principal
                honorarios_estimados = round(base_calc_hon * (hon_pct / 100.0), 2)
                perc_hon_str = f"{hon_pct:g}%"

        soma_custas_adversa = sum(
            self._parse_moeda_ui(self.tree_custas.item(i, 'values')[3])
            for i in self.tree_custas.get_children()
            if len(self.tree_custas.item(i, 'values')) > 3
            and ops.MARCADOR_CUSTA_ADVERSA in str(self.tree_custas.item(i, 'values')[1]).upper()
        ) if hasattr(self, 'tree_custas') else 0.0

        return {
            "modo": modo,
            "soma_custas_adversa": soma_custas_adversa,
            "soma_danos": soma_danos,
            "soma_custas": soma_custas_recuperaveis,
            "soma_sunk": soma_sunk_cost,
            "soma_sunk_superveniente": soma_sunk_superveniente,
            "soma_ded": soma_ded,
            "soma_pagas_acordo": soma_pagas_acordo,
            "credito_principal": credito_principal,
            "honorarios_estimados": honorarios_estimados,
            "perc_hon_str": perc_hon_str,
            "base_hon_str": base_hon_str
        }

    def atualizar_resumo_rapido(self):
        if not hasattr(self, "tree_danos"):
            return

        m = self._calcular_metricas_atuais()
        qtd_danos = len(self.tree_danos.get_children())
        qtd_custas = len(self.tree_custas.get_children())
        qtd_ded = len(self.tree_deducoes.get_children())

        total_custas_aba = m['soma_custas'] + m['soma_sunk']

        self.notebook.tab(self.tab_danos, text=f" 2. Valores / Danos ({qtd_danos} | R$ {m['soma_danos']:,.2f}) ")
        self.notebook.tab(self.tab_custas, text=f" 3. Custas ({qtd_custas} | R$ {total_custas_aba:,.2f}) ")
        self.notebook.tab(self.tab_deducoes, text=f" 4. Bloqueios / Depósitos ({qtd_ded} | R$ {m['soma_ded']:,.2f}) ")

        aviso_datas = ""
        dt_prop = self.vars_param.get("Data Propositura", tk.StringVar()).get().strip()
        dt_tran = self.vars_param.get("Data do Trânsito", tk.StringVar()).get().strip()
        if dt_prop and dt_tran:
            try:
                p_dt = datetime.strptime(dt_prop, "%d/%m/%Y")
                t_dt = datetime.strptime(dt_tran, "%d/%m/%Y")
                if t_dt < p_dt:
                    aviso_datas = "   ⚠️ [Atenção: Data do Trânsito é anterior à Propositura!]"
            except Exception:
                pass

        if m["modo"] == ops.MODO_SUCUMBENCIA:
            custas_cliente = m['soma_custas'] + m['soma_sunk'] - m['soma_custas_adversa']
            texto = (
                f"Pedido não acolhido (histórico, informativo): R$ {m['soma_danos']:,.2f}   -->   "
                f"Custas pagas pela cliente: R$ {custas_cliente:,.2f}   -->   "
                f"(+) Honorários à parte adversa (estim.): R$ {m['honorarios_estimados']:,.2f}   -->   "
                f"(+) Custas [ADVERSA] a reembolsar: R$ {m['soma_custas_adversa']:,.2f}"
            )
        elif m["modo"] == "QUEBRA_ACORDO":
            texto = (
                f"Crédito Base Pendente: R$ {m['credito_principal']:,.2f}   -->   "
                f"(+) Custas a Recuperar: R$ {m['soma_custas']:,.2f}   -->   "
                f"(+) Honorários Base: R$ {m['honorarios_estimados']:,.2f}   -->   "
                f"(-) Bloqueios/Depósitos já abatidos: R$ {m['soma_ded']:,.2f}"
            )
        else:
            texto = (
                f"Dívida Histórica ({qtd_danos} itens): R$ {m['soma_danos']:,.2f}   -->   "
                f"(+) Custas a Recuperar: R$ {m['soma_custas']:,.2f}   -->   "
                f"(+) Honorários Base: R$ {m['honorarios_estimados']:,.2f}   -->   "
                f"(-) Bloqueios/Depósitos: -R$ {m['soma_ded']:,.2f}{aviso_datas}"
            )
        self.lbl_resumo_valores.config(text=texto, fg="#B45309" if aviso_datas else "#0F172A")
        self.salvar_rascunho_auto()

    def salvar_rascunho_auto(self):
        try:
            self._gravar_workbook_template(ARQUIVO_RASCUNHO)
            agora = datetime.now().strftime("%H:%M:%S")
            self.lbl_autosave.config(text=f"● Auto-Save Ativo ({agora})")
        except Exception:
            pass

    def _tentar_restaurar_rascunho(self):
        if ARQUIVO_RASCUNHO.exists():
            try:
                self._carregar_workbook_na_tela(ARQUIVO_RASCUNHO, silencioso=True)
            except Exception:
                pass

    def novo_calculo_limpo(self):
        if not messagebox.askyesno("Limpar Tela", "Deseja limpar todos os campos e iniciar um cálculo novo do zero?"):
            return
        self.modo_calculo.set("SENTENCA")
        defaults_limpos = {
            "Processo": "", "Nome do Cliente": "", "Parte Adversa": "", "Atuação": "AUTOR", "Data do Trânsito": "", "Data da Sentença": "",
            "Termo Inicial Juros": "Desembolso", "Data da Citação": "", "Data do Evento": "",
            "Justiça Gratuita": "Não", "Data Concessão JG": "", "Juros sobre Custas": "Não (Sem Juros)",
            "Pagamento Voluntário 15d": "Não se aplica", "Valor Pagamento Parcial (R$)": "", nash.CAMPO_DATA_PAGAMENTO_PARCIAL: "",
            "Fazenda Pública": "Não", "Honorários Sucumbência (%)": "10", "Honorários Fixos (R$)": "",
            "Base Honorários": "CONDENAÇÃO", "Valor Causa Original": "", "Data Propositura": "",
            "Proporção Honorários (%)": "100%", "Proporção Custas (%)": "100%",
            ops.CAMPO_DESFECHO: list(ops.OPCOES_DESFECHO)[0], ops.CAMPO_REGRA: self.opcoes_regras[0],
            ops.CAMPO_JUROS_HONORARIOS: list(ops.OPCOES_JUROS_HONORARIOS)[0], ops.CAMPO_DATA_INTIMACAO: "",
            ops.CAMPO_MAJORACAO: "", ops.CAMPO_JG_CLIENTE: ops.OPCOES_JG_CLIENTE[0]
        }
        for k, v in defaults_limpos.items():
            if k in self.vars_param:
                self.vars_param[k].set(v)
        for k in self.vars_acordo:
            if "Modalidade" in k:
                self.vars_acordo[k].set(self.opcoes_vencimento_acordo[0])
            elif "Regra" in k:
                self.vars_acordo[k].set(self.opcoes_regras[0])
            elif "Multa" in k or "Honorários" in k:
                self.vars_acordo[k].set("20")
            else:
                self.vars_acordo[k].set("")
        for t in ('danos', 'custas', 'deducoes', 'acordo_pagas'):
            self.limpar_tree(t)
        self.aplicar_modo_calculo()
        self.salvar_rascunho_auto()

    def ao_fechar_janela(self):
        self.salvar_rascunho_auto()
        self.root.destroy()

    def _extrair_tupla_versao(self, v_str):
        nums = [int(x) for x in re.findall(r"\d+", str(v_str))][:3]
        return tuple(nums) if nums else (0, 0, 0)

    def verificar_atualizacao_background(self, silencioso=True):
        def _worker():
            try:
                versao_local = getattr(nash, "__version__", "4.3.0")
                tag_remota = ""
                url_exe = None
                url_html = f"https://github.com/{GITHUB_REPO}/releases"

                # 1. Lê diretamente a variável __version__ do nash.py na branch main do GitHub
                url_raw = f"https://raw.githubusercontent.com/{GITHUB_REPO}/main/nash.py"
                req_raw = urllib.request.Request(url_raw, headers={"User-Agent": "NashSystem-Updater"})
                with urllib.request.urlopen(req_raw, timeout=10) as resp_raw:
                    conteudo_nash = resp_raw.read().decode("utf-8", errors="ignore")
                    match_ver = re.search(r'__version__\s*=\s*["\']([^"\']+)["\']', conteudo_nash)
                    if match_ver:
                        tag_remota = match_ver.group(1)

                # 2. Busca no GitHub Releases o instalador .exe (se existir compilado pela Action)
                try:
                    url_api = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
                    req_api = urllib.request.Request(url_api, headers={"User-Agent": "NashSystem-Updater"})
                    with urllib.request.urlopen(req_api, timeout=10) as resp_api:
                        dados = json.loads(resp_api.read().decode("utf-8"))
                        if not tag_remota:
                            tag_remota = dados.get("tag_name", "")
                        url_html = dados.get("html_url", url_html)
                        for asset in dados.get("assets", []):
                            if str(asset.get("name", "")).lower().endswith(".exe"):
                                url_exe = asset.get("browser_download_url")
                                break
                except Exception:
                    pass

                # 3. Compara a versão do código na nuvem com a versão local instalada
                if tag_remota and self._extrair_tupla_versao(tag_remota) > self._extrair_tupla_versao(versao_local):
                    self.root.after(0, lambda: self._oferecer_atualizacao(tag_remota, versao_local, url_exe, url_html))
                elif not silencioso:
                    self.root.after(0, lambda: messagebox.showinfo(
                        "Sistema Atualizado",
                        f"Você já está utilizando a versão mais recente do Nash System (v{versao_local})."
                    ))
            except Exception as e:
                erro_str = str(e)
                if not silencioso:
                    self.root.after(0, lambda: messagebox.showwarning(
                        "Verificação de Atualização",
                        f"Não foi possível consultar atualizações no momento:\n{erro_str}"
                    ))

        threading.Thread(target=_worker, daemon=True).start()

    def _oferecer_atualizacao(self, tag_remota, versao_local, url_exe, url_html):
        resp = messagebox.askyesno(
            "Atualização Automática — Nash System",
            f"Uma nova versão do Nash System ({tag_remota}) está disponível!\n"
            f"(Versão instalada: v{versao_local})\n\n"
            "O sistema irá baixar e instalar a atualização automaticamente em segundo plano "
            "(não exige desinstalar e mantém o seu rascunho atual salvo).\n\n"
            "Deseja atualizar agora?"
        )
        if not resp:
            return
        self.salvar_rascunho_auto()
        if url_exe and sys.platform.startswith("win"):
            self._baixar_e_executar_instalador(url_exe)
        else:
            import webbrowser
            webbrowser.open(url_html)

    def _baixar_e_executar_instalador(self, url_exe):
        progresso_win = tk.Toplevel(self.root)
        progresso_win.title("Atualizando Nash System...")
        progresso_win.geometry("420x130")
        progresso_win.transient(self.root)
        progresso_win.grab_set()
        tk.Label(progresso_win, text="Baixando atualização automática... Aguarde alguns segundos.", font=("Arial", 10, "bold")).pack(pady=15)
        barra = ttk.Progressbar(progresso_win, mode="indeterminate", length=360)
        barra.pack(pady=10)
        barra.start(10)

        def _download():
            try:
                destino = Path(tempfile.gettempdir()) / "Instalador_Nash_Update.exe"
                req = urllib.request.Request(url_exe, headers={"User-Agent": "NashSystem-Updater"})
                with urllib.request.urlopen(req, timeout=60) as r, open(destino, "wb") as f:
                    f.write(r.read())
                subprocess.Popen([str(destino), "/SILENT", "/CLOSEAPPLICATIONS", "/RESTARTAPPLICATIONS"])
                self.root.after(0, self.root.destroy)
            except Exception as e:
                erro_dl = str(e)
                self.root.after(0, lambda: [
                    progresso_win.destroy(),
                    messagebox.showerror("Erro ao Atualizar", f"Falha ao baixar instalador:\n{erro_dl}")
                ])

        threading.Thread(target=_download, daemon=True).start()

    def atualizar_dashboard(self):
        m = self._calcular_metricas_atuais()
        total_pedido = m["credito_principal"]
        total_custas = m["soma_custas"]
        total_sunk = m["soma_sunk"]

        if total_pedido <= 0:
            self.lbl_status.config(text="Sem dados de crédito/pedido para análise.", fg="gray")
            self.canvas_pizza.delete("all")
            self.lbl_detalhes.config(text="")
            return

        proporcao = total_custas / total_pedido
        atuacao = self.vars_param.get("Atuação", tk.StringVar()).get().strip().upper()
        jg_ativa = self.vars_param.get("Justiça Gratuita", tk.StringVar()).get().startswith("Sim")
        parte_adversa = "Autor" if atuacao == "RÉU" else "Réu"

        self.canvas_pizza.delete("all")
        angulo_custas = min(360, (proporcao * 360))
        angulo_restante = max(0, 360 - angulo_custas)

        if proporcao >= 0.70:
            cor_custas = "#FF4C4C"
            texto_status = "🔴 INVIABILIDADE ECONÔMICA"
        elif proporcao >= 0.50:
            cor_custas = "#FFD700"
            texto_status = "🟡 ATENÇÃO: RISCO FINANCEIRO"
        elif jg_ativa and total_custas > 0:
            cor_custas = "#FFD700"
            texto_status = "🟡 ATENÇÃO: SUNK COST (JUSTIÇA GRATUITA)"
        else:
            cor_custas = "#4CAF50"
            texto_status = "🟢 OPERAÇÃO SAUDÁVEL"

        self.canvas_pizza.create_arc(10, 10, 290, 290, start=90, extent=-angulo_custas, fill=cor_custas, outline="white", width=2)
        self.canvas_pizza.create_arc(10, 10, 290, 290, start=90-angulo_custas, extent=-angulo_restante, fill="#2196F3", outline="white", width=2)

        self.lbl_status.config(text=texto_status, fg=cor_custas)
        texto_detalhes = (
            f"Crédito Base Exigível: R$ {total_pedido:,.2f}\n"
            f"Custas a Recuperar: R$ {total_custas:,.2f}\n"
            f"Honorários Estimados: R$ {m['honorarios_estimados']:,.2f}\n"
            f"Comprometimento em Custas: {proporcao*100:.2f}%\n\n"
        )
        if jg_ativa and total_sunk > 0:
            texto_detalhes += f"⚠ Oponente ({parte_adversa}) possui Justiça Gratuita.\nVocê possui R$ {total_sunk:,.2f} classificados como Sunk Cost (Irrecuperável)."
        else:
            texto_detalhes += f"Oponente ({parte_adversa}) NÃO possui Justiça Gratuita.\nHá expectativa legal de recuperar as custas no fim do processo."

        self.lbl_detalhes.config(text=texto_detalhes)

    def colar_do_excel(self, tipo_tree):
        try:
            texto = self.root.clipboard_get()
        except Exception:
            messagebox.showwarning("Área de Transferência Vazia", "Copie as células no Excel (Ctrl+C) antes de clicar em Colar.")
            return

        linhas = [l for l in texto.splitlines() if l.strip()]
        if not linhas:
            return

        tree_alvo = getattr(self, f"tree_{tipo_tree}")
        qtd_cols = len(tree_alvo["columns"])
        incluidos = 0
        for l in linhas:
            partes = [p.strip() for p in l.split("\t")]
            if len(partes) < 2:
                continue
            valores = (partes + [""] * qtd_cols)[:qtd_cols]
            if tipo_tree == "danos" and not valores[4]:
                valores[4] = "R1"
            tree_alvo.insert("", "end", values=valores)
            incluidos += 1

        self._ao_modificar_dados()
        if incluidos:
            messagebox.showinfo("Colagem Concluída", f"{incluidos} linha(s) colada(s) com sucesso!")

    def popup_generico(self, tipo_tree, item_selecionado=None):
        popup = tk.Toplevel(self.root)
        popup.transient(self.root)
        popup.grab_set()

        if tipo_tree == 'danos':
            popup.title("Editar Dano" if item_selecionado else "Adicionar Dano")
            campos = ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico', 'Regra', 'Data Juros', 'Valor Ped. Inicial', 'Data do Pedido']
            tree_alvo = self.tree_danos
        elif tipo_tree == 'custas':
            popup.title("Editar Custa" if item_selecionado else "Adicionar Custa")
            campos = ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico']
            tree_alvo = self.tree_custas
        elif tipo_tree == 'deducoes':
            popup.title("Editar Dedução" if item_selecionado else "Adicionar Depósito/Bloqueio")
            campos = ['ID / Folha', 'Data bloqueio/deposito', 'Valor']
            tree_alvo = self.tree_deducoes
        elif tipo_tree == 'acordo_pagas':
            popup.title("Editar Parcela Paga" if item_selecionado else "Adicionar Parcela Paga")
            campos = ['Identificação / Parcela', 'Data do Pagamento', 'Valor Pago (R$)']
            tree_alvo = self.tree_acordo_pagas

        entradas = {}
        valores_atuais = tree_alvo.item(item_selecionado, 'values') if item_selecionado else [''] * len(campos)

        for i, campo in enumerate(campos):
            ttk.Label(popup, text=f"{campo}:").grid(row=i, column=0, padx=10, pady=5, sticky="w")

            if campo == 'Regra':
                ent = ttk.Combobox(popup, values=self.opcoes_regras, state="readonly", width=42)
                val_atual = str(valores_atuais[i]) if i < len(valores_atuais) and valores_atuais[i] else ""
                encontrou = False
                for opt in self.opcoes_regras:
                    if opt.startswith(val_atual) and val_atual:
                        ent.set(opt)
                        encontrou = True
                        break
                if not encontrou:
                    ent.current(0)
            else:
                ent = ttk.Entry(popup, width=40)
                if i < len(valores_atuais) and valores_atuais[i]:
                    ent.insert(0, valores_atuais[i])
                if "Data" in campo:
                    ent.config(validate="key", validatecommand=self.vcmd_data)
                    ent.bind('<KeyRelease>', self.aplicar_mascara_data)

            ent.grid(row=i, column=1, padx=10, pady=5)
            entradas[campo] = ent

        def salvar():
            novos_valores = []
            for c in campos:
                val = entradas[c].get()
                if c == 'Regra' and " - " in val:
                    val = val.split(" - ")[0]
                novos_valores.append(val)

            if item_selecionado:
                tree_alvo.item(item_selecionado, values=novos_valores)
            else:
                tree_alvo.insert('', 'end', values=novos_valores)
            self._ao_modificar_dados()
            popup.destroy()

        ttk.Button(popup, text="Salvar Alterações" if item_selecionado else "Salvar Linha", command=salvar).grid(row=len(campos), column=0, columnspan=2, pady=15)

    def editar_selecionado(self, tipo_tree):
        tree = getattr(self, f"tree_{tipo_tree}")
        selecionados = tree.selection()
        if not selecionados:
            messagebox.showwarning("Aviso", "Selecione uma linha para editar.")
            return
        self.popup_generico(tipo_tree, item_selecionado=selecionados[0])

    def remover_selecionado(self, tipo_tree):
        tree = getattr(self, f"tree_{tipo_tree}")
        for item in tree.selection():
            tree.delete(item)
        self._ao_modificar_dados()

    def limpar_tree(self, tipo_tree):
        tree = getattr(self, f"tree_{tipo_tree}")
        for item in tree.get_children():
            tree.delete(item)
        self._ao_modificar_dados()

    def _carregar_workbook_na_tela(self, caminho, silencioso=False):
        wb = load_workbook(caminho, data_only=True)

        modo_salvo = ""
        if 'Parametros' in wb.sheetnames:
            ws = wb['Parametros']
            for row in ws.iter_rows(values_only=True):
                if row and row[0]:
                    chave = str(row[0]).strip()
                    valor = row[1] if len(row) > 1 and row[1] is not None else ""
                    if isinstance(valor, datetime):
                        valor = valor.strftime("%d/%m/%Y")
                    if chave == ops.CAMPO_MODO:
                        modo_salvo = str(valor).strip()
                    elif chave == ops.CAMPO_REGRA:
                        # O template grava só o código (R1...R7); a tela mostra o rótulo completo.
                        val_str = str(valor)
                        self.vars_param[chave].set(next((o for o in self.opcoes_regras if val_str and o.startswith(val_str)), val_str))
                    elif chave in self.vars_param:
                        self.vars_param[chave].set(str(valor))

        def carregar_tree(sheet_name, tree_widget, cols_esperadas):
            if sheet_name in wb.sheetnames:
                for item in tree_widget.get_children():
                    tree_widget.delete(item)
                ws = wb[sheet_name]
                headers = [cell.value for cell in ws[1]]
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not any(row):
                        continue
                    row_data = dict(zip(headers, row))
                    valores = []
                    for col in cols_esperadas:
                        val = row_data.get(col, "")
                        val = val if val is not None else ""
                        if isinstance(val, datetime):
                            val = val.strftime("%d/%m/%Y")
                        valores.append(str(val))
                    if any(v.strip() for v in valores):
                        tree_widget.insert('', 'end', values=valores)

        carregar_tree('Danos', self.tree_danos, ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico', 'Regra', 'Data Juros', 'Valor Pedido Inicial', 'Data do Pedido'])
        carregar_tree('Custas', self.tree_custas, ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico'])
        carregar_tree('Deducoes', self.tree_deducoes, ['ID / Folha', 'Data bloqueio/deposito', 'Valor'])

        if 'Acordo_Params' in wb.sheetnames:
            ws = wb['Acordo_Params']
            for row in ws.iter_rows(values_only=True):
                if row and row[0]:
                    chave = str(row[0]).strip()
                    valor = row[1] if len(row) > 1 and row[1] is not None else ""
                    if isinstance(valor, datetime):
                        valor = valor.strftime("%d/%m/%Y")
                    if chave in self.vars_acordo:
                        val_str = str(valor)
                        if chave == "Regra de Atualização Pós-Quebra":
                            for opt in self.opcoes_regras:
                                if opt.startswith(val_str):
                                    val_str = opt
                                    break
                        self.vars_acordo[chave].set(val_str)

        carregar_tree('Acordo_Pagas', self.tree_acordo_pagas, ['Identificação / Parcela', 'Data do Pagamento', 'Valor Pago (R$)'])

        val_conf_carregado = self._parse_moeda_ui(self.vars_acordo.get("Valor Original Confessado (Sem Desconto)", tk.StringVar()).get())
        if val_conf_carregado > 0 or len(self.tree_acordo_pagas.get_children()) > 0:
            self.modo_calculo.set("QUEBRA_ACORDO")
            self.aplicar_modo_calculo()
        # Templates a partir da v4.7.0 gravam o modo escolhido; ele prevalece sobre a dedução acima.
        if modo_salvo in ("SENTENCA", "EXECUCAO_EXTRA", "QUEBRA_ACORDO", ops.MODO_SUCUMBENCIA):
            self.modo_calculo.set(modo_salvo)
            self.aplicar_modo_calculo()

        self.root.after(100, self.atualizar_dashboard)
        self.root.after(100, self.atualizar_resumo_rapido)
        if not silencioso:
            messagebox.showinfo("Sucesso", "Planilha carregada com sucesso!")

    def importar_planilha(self):
        caminho = filedialog.askopenfilename(title="Selecione o Template Excel", filetypes=[("Planilha Excel", "*.xlsx")])
        if not caminho:
            return
        try:
            self._carregar_workbook_na_tela(caminho, silencioso=False)
        except Exception as e:
            messagebox.showerror("Erro ao Importar", f"Ocorreu um erro ao tentar ler a planilha:\n{str(e)}")

    def calcular_direto_planilha(self):
        caminho_in = filedialog.askopenfilename(title="Selecione o Template preenchido no Excel", filetypes=[("Planilha Excel", "*.xlsx")])
        if not caminho_in:
            return
        try:
            self._carregar_workbook_na_tela(caminho_in, silencioso=True)
            p_in = Path(caminho_in)
            nome_sugerido = p_in.name.replace("template ", "laudo ").replace("Template ", "laudo ")
            if nome_sugerido == p_in.name:
                nome_sugerido = f"laudo_{p_in.name}"
            caminho_out = filedialog.asksaveasfilename(
                title="Onde salvar o Laudo de Liquidação?",
                initialdir=str(p_in.parent),
                initialfile=nome_sugerido,
                defaultextension=".xlsx",
                filetypes=[("Planilha Excel", "*.xlsx")]
            )
            if not caminho_out:
                return
            self._disparar_thread_motor(Path(caminho_in), Path(caminho_out))
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível processar a planilha selecionada:\n{e}")

    def _gravar_workbook_template(self, caminho_arquivo):
        wb = Workbook()
        f_bold = Font(bold=True)
        borda = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        fill_cinza = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

        def salvar_params(aba, dicionario):
            ws = wb.create_sheet(aba) if aba != 'Parametros' else wb.active
            ws.title = aba
            for r_idx, (chave, var_tk) in enumerate(dicionario.items(), 1):
                val = var_tk.get()
                if 'Regra' in chave and ' - ' in val:
                    val = val.split(' - ')[0]
                c1 = ws.cell(row=r_idx, column=1, value=chave)
                c1.font = f_bold
                c1.fill = fill_cinza
                c1.border = borda
                ws.cell(row=r_idx, column=2, value=val).border = borda
            ws.column_dimensions['A'].width = 38
            ws.column_dimensions['B'].width = 35

        def salvar_tree(aba, tree_widget, headers):
            ws = wb.create_sheet(aba)
            for col_idx, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_idx, value=h)
                cell.font = f_bold
                cell.fill = fill_cinza
                cell.border = borda
                ws.column_dimensions[chr(64+col_idx)].width = 20
            for row_idx, item in enumerate(tree_widget.get_children(), 2):
                for col_idx, val in enumerate(tree_widget.item(item, 'values'), 1):
                    ws.cell(row=row_idx, column=col_idx, value=val).border = borda

        salvar_params('Parametros', {**self.vars_param, ops.CAMPO_MODO: self.modo_calculo})
        salvar_tree('Danos', self.tree_danos, ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico', 'Regra', 'Data Juros', 'Valor Pedido Inicial', 'Data do Pedido'])
        salvar_tree('Custas', self.tree_custas, ['ID / Folha', 'Descrição', 'Data Desembolso', 'Valor Histórico'])
        salvar_tree('Deducoes', self.tree_deducoes, ['ID / Folha', 'Data bloqueio/deposito', 'Valor'])
        salvar_params('Acordo_Params', self.vars_acordo)
        salvar_tree('Acordo_Pagas', self.tree_acordo_pagas, ['Identificação / Parcela', 'Data do Pagamento', 'Valor Pago (R$)'])

        wb.save(caminho_arquivo)

    def salvar_apenas_template(self):
        processo_bruto = self.vars_param["Processo"].get().strip() or "sem_numero"
        processo_seguro = "".join(c for c in processo_bruto if c not in r'\/:*?"<>|')
        data_atual = datetime.now().strftime("%d.%m.%Y")

        caminho = filedialog.asksaveasfilename(
            title="Salvar Template Excel",
            defaultextension=".xlsx",
            initialfile=f"template {processo_seguro} {data_atual}.xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")]
        )
        if not caminho:
            return
        try:
            self._gravar_workbook_template(Path(caminho))
            messagebox.showinfo("Template Salvo", f"Template guardado com sucesso em:\n{caminho}")
        except Exception as e:
            messagebox.showerror("Erro ao Salvar Template", str(e))

    def _coletar_snapshot_analytics(self):
        """Lê da tela os dados do registro gerencial. Deve rodar na thread principal (Tkinter)."""
        return {
            "metricas": self._calcular_metricas_atuais(),
            "processo": self.vars_param.get("Processo", tk.StringVar()).get().strip(),
            "atuacao": self.vars_param.get("Atuação", tk.StringVar()).get().strip().upper(),
            "modalidade_acordo": self.vars_acordo.get("Modalidade de Vencimento", tk.StringVar()).get(),
        }

    def registrar_calculo_analytics(self, snapshot, resultado_motor):
        """Grava o registro gerencial de um cálculo concluído e o envia à pasta de rede.

        Só é chamado depois de o motor terminar com sucesso, para não registrar cálculos
        cancelados ou com erro, nem gerar dois registros (estimado e real) por cálculo.
        """
        try:
            m = snapshot["metricas"]
            modo_sucumbencia = m["modo"] == ops.MODO_SUCUMBENCIA
            # No modo 4 as custas da cliente já entram na perda; contá-las como sunk cost seria dupla contagem.
            total_s = 0.0 if modo_sucumbencia else m["soma_sunk"]
            total_c = max(0.0, float(resultado_motor.get("total_custas_atualizado", m["soma_custas"])) - m["soma_sunk_superveniente"])
            dados = {
                "versao_nash": getattr(nash, "__version__", ""),
                "processo": snapshot["processo"],
                "tipo_acao": m["modo"],
                "modalidade_acordo": snapshot["modalidade_acordo"],
                "base_honorarios": m["base_hon_str"],
                "percentual_honorarios": m["perc_hon_str"],
                "total_custas": round(total_c, 2),
                "total_sunk": round(total_s, 2),
                "total_creditos": round(float(resultado_motor.get("total_creditos_atualizado", m["credito_principal"])), 2),
                "total_honorarios": round(float(resultado_motor.get("total_honorarios_atualizado", m["honorarios_estimados"])), 2),
                "atuacao": snapshot["atuacao"],
                "valor_evitado": round(float(resultado_motor.get("valor_evitado_analytics", 0.0)), 2),
            }
            if modo_sucumbencia:
                dados[analytics_nash.CAMPO_RESULTADO] = str(resultado_motor.get(analytics_nash.CAMPO_RESULTADO, ""))
                for campo in (analytics_nash.CAMPO_PERDA, analytics_nash.CAMPO_PERDA_SUSPENSA, analytics_nash.CAMPO_PRETENSAO):
                    dados[campo] = round(analytics_nash.valor_monetario(resultado_motor, campo), 2)
            analytics_nash.gravar_registro(dados, getpass.getuser())
            self._sincronizar_analytics_background()
            if hasattr(self, "tree_analytics"):
                self.root.after(100, self.carregar_dados_analytics)
        except Exception:
            nash.logging.exception("evento=registrar_analytics resultado=falha")

    def _sincronizar_analytics_background(self):
        """Copia os registros pendentes para a pasta de rede sem travar a tela (a rede pode estar lenta)."""
        def _worker():
            try:
                analytics_nash.sincronizar_com_rede(getpass.getuser())
            except Exception:
                nash.logging.exception("evento=sincronizar_rede resultado=falha")
        threading.Thread(target=_worker, daemon=True).start()

    def _atualizar_status_rede(self):
        pasta = analytics_nash.obter_pasta_rede()
        if pasta is None:
            self.lbl_rede.config(text="⚠ Pasta de rede não configurada", fg="#FCD34D")
        elif not pasta.is_dir():
            self.lbl_rede.config(text="⚠ Pasta de rede inacessível", fg="#FCA5A5")
        else:
            self.lbl_rede.config(text="● Rede conectada", fg="#86EFAC")

    def configurar_pasta_rede(self):
        """Permite escolher, uma vez por máquina, a pasta compartilhada que recebe os registros.

        No campo "Seleção" da janela também é possível colar \\\\servidor\\pasta ou o endereço
        smb://... copiado do gerenciador de arquivos.
        """
        atual = analytics_nash.obter_pasta_rede()
        inicial = atual if (atual and atual.is_dir()) else None
        if inicial is None and analytics_nash.PASTA_GVFS_LINUX and analytics_nash.PASTA_GVFS_LINUX.is_dir():
            inicial = analytics_nash.PASTA_GVFS_LINUX  # Linux: compartilhamentos abertos no Nautilus
        escolha = filedialog.askdirectory(
            title="Escolha a pasta compartilhada do escritório para os registros do Nash",
            initialdir=str(inicial or Path.home()),
            mustexist=False
        )
        if not escolha:
            return
        pasta = analytics_nash.normalizar_caminho_rede(escolha)
        erro = analytics_nash.validar_pasta_rede(pasta)
        if erro:
            messagebox.showerror("Pasta de Rede", f"{erro}\n\nNada foi alterado. Confira se a pasta está conectada e tente de novo.")
            return
        try:
            analytics_nash.salvar_pasta_rede(pasta)
            copiados = analytics_nash.sincronizar_com_rede(getpass.getuser(), pasta)
        except Exception as e:
            messagebox.showerror("Pasta de Rede", f"Não foi possível usar a pasta escolhida:\n{e}")
            return
        self._atualizar_status_rede()
        if hasattr(self, "tree_analytics"):
            self.carregar_dados_analytics()
        messagebox.showinfo("Pasta de Rede", f"Pasta configurada:\n{pasta}\n\n{copiados} registro(s) enviado(s) agora.")

    def salvar_e_gerar(self):
        try:
            processo_bruto = self.vars_param["Processo"].get().strip() or "sem_numero"
            processo_seguro = "".join(c for c in processo_bruto if c not in r'\/:*?"<>|')
            data_atual = datetime.now().strftime("%d.%m.%Y")

            caminho_destino = filedialog.asksaveasfilename(
                title="Salvar Laudo de Liquidação",
                defaultextension=".xlsx",
                initialfile=f"laudo {processo_seguro} {data_atual}.xlsx",
                filetypes=[("Planilha Excel", "*.xlsx"), ("Todos os arquivos", "*.*")]
            )
            if not caminho_destino:
                return

            path_destino = Path(caminho_destino)
            pasta_destino = path_destino.parent
            nome_base = path_destino.stem
            nome_template = pasta_destino / f"template {processo_seguro} {data_atual}.xlsx"
            nome_laudo_xls = pasta_destino / f"{nome_base}.xlsx"

            self._gravar_workbook_template(nome_template)
            self._disparar_thread_motor(nome_template, nome_laudo_xls)

        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Falha ao preparar o Excel:\n{str(e)}")

    def _disparar_thread_motor(self, nome_template, nome_laudo_xls):
        self.btn_processar.config(state="disabled")
        pasta_destino = Path(nome_laudo_xls).parent
        # Os dados da tela são lidos aqui, na thread principal: o Tkinter não é seguro entre threads.
        snapshot_analytics = self._coletar_snapshot_analytics()

        def thread_calculo():
            try:
                resultado = nash.executar_nash(str(nome_template), str(nome_laudo_xls))

                def sucesso():
                    if isinstance(resultado, dict):
                        self.registrar_calculo_analytics(snapshot_analytics, resultado)
                    msg_base = (
                        f"Processamento finalizado com sucesso!\n\n"
                        f"• Template salvo: {Path(nome_template).name}\n"
                        f"• Laudo salvo: {Path(nome_laudo_xls).name}\n"
                        f"• Pasta: {pasta_destino}"
                    )
                    if isinstance(resultado, dict) and resultado.get("nivel") in ["ALERTA", "CRITICO"]:
                        msg_alerta = resultado.get("mensagem", "")
                        messagebox.showwarning("Aviso de Viabilidade Financeira", f"{msg_base}\n\n⚠️ {msg_alerta}")
                    else:
                        messagebox.showinfo("Cálculo Concluído", msg_base)
                    self.btn_processar.config(state="normal")
                self.root.after(0, sucesso)
            except Exception as e:
                erro_msg = str(e)
                def falha():
                    messagebox.showerror("Erro no Motor Matemático", f"O cálculo falhou:\n\n{erro_msg}")
                    self.btn_processar.config(state="normal")
                self.root.after(0, falha)

        threading.Thread(target=thread_calculo, daemon=True).start()

    def criar_aba_dashboard_restrita(self):
        usuario_atual = getpass.getuser().lower()
        if usuario_atual not in USUARIOS_DASHBOARD_ADMIN:
            return

        self.aba_dashboard_admin = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.aba_dashboard_admin, text=" 7. Dashboard (Admin) ")

        frame_topo = tk.Frame(self.aba_dashboard_admin)
        frame_topo.pack(fill="x", pady=(0, 8))

        tk.Label(
            frame_topo,
            text="📊 Analytics - Visão Geral de Cálculos",
            font=("Arial", 13, "bold"), fg="#1F3864"
        ).pack(side="left")
        ttk.Button(frame_topo, text="📤 Enviar Resumo", command=self.enviar_resumo_telegram).pack(side="right", padx=6)
        ttk.Button(frame_topo, text="🗑️ Excluir Selecionado", command=self.excluir_calculo_analytics_selecionado).pack(side="right", padx=6)
        ttk.Button(frame_topo, text="🔄 Recarregar", command=self.carregar_dados_analytics).pack(side="right", padx=6)

        self.frame_cards = tk.Frame(self.aba_dashboard_admin)
        self.frame_cards.pack(fill="x", pady=8)

        # Azuis (Recebíveis)
        self.lbl_total_creditos = tk.Label(
            self.frame_cards, text="Crédito (Autor)\nR$ 0,00",
            font=("Arial", 11, "bold"), bg="#EFF6FF", fg="#1D4ED8", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_creditos.pack(side="left", expand=True, fill="both", padx=2)

        self.lbl_total_custas = tk.Label(
            self.frame_cards, text="Custas (Recuperar)\nR$ 0,00",
            font=("Arial", 11, "bold"), bg="#EFF6FF", fg="#1D4ED8", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_custas.pack(side="left", expand=True, fill="both", padx=2)

        self.lbl_total_honorarios = tk.Label(
            self.frame_cards, text="Honorários\nR$ 0,00",
            font=("Arial", 11, "bold"), bg="#EFF6FF", fg="#1D4ED8", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_honorarios.pack(side="left", expand=True, fill="both", padx=2)

        # Verde (Performance)
        self.lbl_total_evitado = tk.Label(
            self.frame_cards, text="Êxito (Réu)\nR$ 0,00",
            font=("Arial", 11, "bold"), bg="#F0FDF4", fg="#16A34A", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_evitado.pack(side="left", expand=True, fill="both", padx=2)

        # Vermelho (Prejuízo): perda nas improcedências/extinções do polo ativo (modo 4)
        self.lbl_total_perda = tk.Label(
            self.frame_cards, text="Perda (Sucumbência)\nR$ 0,00",
            font=("Arial", 11, "bold"), bg="#FEF2F2", fg="#DC2626", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_perda.pack(side="left", expand=True, fill="both", padx=2)

        self.lbl_total_sunk = tk.Label(
            self.frame_cards, text="Sunk Cost\nR$ 0,00",
            font=("Arial", 11, "bold"), bg="#FEF2F2", fg="#DC2626", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_sunk.pack(side="left", expand=True, fill="both", padx=2)

        # Cinza (Métrica)
        self.lbl_total_processos = tk.Label(
            self.frame_cards, text="Cálculos\n0",
            font=("Arial", 11, "bold"), bg="#F1F5F9", fg="#475569", padx=10, pady=10, relief="groove"
        )
        self.lbl_total_processos.pack(side="left", expand=True, fill="both", padx=2)

        colunas = ("data", "usuario", "tipo", "processo", "creditos", "evitado", "perda", "custas", "sunk", "honorarios")
        self.tree_analytics = ttk.Treeview(self.aba_dashboard_admin, columns=colunas, show="headings", height=14)

        self.tree_analytics.heading("data", text="Última Data")
        self.tree_analytics.heading("usuario", text="Usuário")
        self.tree_analytics.heading("tipo", text="Tipo de Ação")
        self.tree_analytics.heading("processo", text="Processo")
        self.tree_analytics.heading("creditos", text="Crédito (A)")
        self.tree_analytics.heading("evitado", text="Êxito (R)")
        self.tree_analytics.heading("perda", text="Perda (Suc.)")
        self.tree_analytics.heading("custas", text="Custas (Rec)")
        self.tree_analytics.heading("sunk", text="Sunk Cost")
        self.tree_analytics.heading("honorarios", text="Honorários")

        self.tree_analytics.column("data", width=75, anchor="center")
        self.tree_analytics.column("usuario", width=65, anchor="center")
        self.tree_analytics.column("tipo", width=120, anchor="w")
        self.tree_analytics.column("processo", width=140, anchor="center")
        self.tree_analytics.column("creditos", width=100, anchor="center")
        self.tree_analytics.column("evitado", width=100, anchor="center")
        self.tree_analytics.column("perda", width=100, anchor="center")
        self.tree_analytics.column("custas", width=95, anchor="center")
        self.tree_analytics.column("sunk", width=95, anchor="center")
        self.tree_analytics.column("honorarios", width=115, anchor="center")

        scroll = ttk.Scrollbar(self.aba_dashboard_admin, orient="vertical", command=self.tree_analytics.yview)
        self.tree_analytics.configure(yscrollcommand=scroll.set)

        self.tree_analytics.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.carregar_dados_analytics()

    def _formatar_brl(self, valor):
        return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def carregar_dados_analytics(self):
        for item in self.tree_analytics.get_children():
            self.tree_analytics.delete(item)

        processos_unicos = {}

        # Lê os registros desta máquina e os de todas as máquinas na pasta de rede.
        for caminho in analytics_nash.listar_arquivos_registro():
            arquivo = caminho.name
            try:
                dados = analytics_nash.ler_registro(caminho)

                proc_bruto = str(dados.get("processo", "")).strip()
                proc_limpo = re.sub(r"\D", "", proc_bruto)
                chave_proc = proc_limpo if proc_limpo else f"sem_cnj_{arquivo}"

                data_hora_str = str(dados.get("data_hora", "1970-01-01 00:00:00"))
                if chave_proc not in processos_unicos or data_hora_str >= processos_unicos[chave_proc]["data_hora"]:
                    processos_unicos[chave_proc] = {
                        "data_hora": data_hora_str,
                        "dados": dados
                    }
            except Exception as e:
                print(f"Erro ao ler {arquivo}: {e}")

        total_custas = 0.0
        total_sunk = 0.0
        total_creditos = 0.0
        total_evitado = 0.0
        total_honorarios = 0.0
        total_perda = 0.0
        total_perda_suspensa = 0.0
        total_calc = len(processos_unicos)

        itens_ordenados = sorted(processos_unicos.values(), key=lambda x: x["data_hora"], reverse=True)

        for item_proc in itens_ordenados:
            dados = item_proc["dados"]
            custas_val = float(dados.get("total_custas", 0.0) or 0.0)
            sunk_val = float(dados.get("total_sunk", 0.0) or 0.0)
            creditos_val = float(dados.get("total_creditos", 0.0) or 0.0)
            evitado_val = float(dados.get("valor_evitado", 0.0) or 0.0)
            perda_val, perda_susp_val = analytics_nash.perda_sucumbencia(dados)

            if "total_honorarios" in dados and dados.get("total_honorarios") is not None:
                hon_val = float(dados.get("total_honorarios", 0.0) or 0.0)
            else:
                perc_raw = str(dados.get("percentual_honorarios", "0")).replace("%", "").strip()
                perc_num = self._parse_moeda_ui(perc_raw)
                hon_val = round(creditos_val * (perc_num / 100.0), 2)

            total_custas += custas_val
            total_sunk += sunk_val
            total_creditos += creditos_val
            total_evitado += evitado_val
            total_honorarios += hon_val
            total_perda += perda_val
            total_perda_suspensa += perda_susp_val

            custas_str = self._formatar_brl(custas_val)
            sunk_str = self._formatar_brl(sunk_val)
            creditos_str = self._formatar_brl(creditos_val)
            evitado_str = self._formatar_brl(evitado_val)
            perda_str = self._formatar_brl(perda_val) + (f" (+{self._formatar_brl(perda_susp_val)} susp.)" if perda_susp_val > 0 else "")
            perc_txt = str(dados.get("percentual_honorarios", "")).strip()
            if perc_txt and not perc_txt.endswith("%") and perc_txt != "Fixos":
                perc_txt += "%"
            hon_str = f"{self._formatar_brl(hon_val)} ({perc_txt})" if perc_txt else self._formatar_brl(hon_val)

            data_curta = str(dados.get("data_hora", "")).split(" ")[0]
            usuario_maq = str(dados.get("usuario_maquina", "") or "Local")
            tipo_acao = str(dados.get("tipo_acao", "") or "-")
            proc_exibicao = str(dados.get("processo", "") or "Sem número")

            self.tree_analytics.insert("", "end", values=(
                data_curta,
                usuario_maq,
                tipo_acao,
                proc_exibicao,
                creditos_str,
                evitado_str,
                perda_str,
                custas_str,
                sunk_str,
                hon_str
            ))

        self.lbl_total_custas.config(text=f"Custas (Recuperar)\n{self._formatar_brl(total_custas)}")
        self.lbl_total_sunk.config(text=f"Sunk Cost\n{self._formatar_brl(total_sunk)}")
        self.lbl_total_creditos.config(text=f"Crédito (Autor)\n{self._formatar_brl(total_creditos)}")
        self.lbl_total_evitado.config(text=f"Êxito (Réu)\n{self._formatar_brl(total_evitado)}")
        texto_perda = f"Perda (Sucumbência)\n{self._formatar_brl(total_perda)}"
        if total_perda_suspensa > 0:
            texto_perda += f"\n+ {self._formatar_brl(total_perda_suspensa)} suspensos (JG)"
        self.lbl_total_perda.config(text=texto_perda)
        self.lbl_total_honorarios.config(text=f"Honorários\n{self._formatar_brl(total_honorarios)}")
        self.lbl_total_processos.config(text=f"Cálculos Realizados\n{total_calc}")

    def excluir_calculo_analytics_selecionado(self):
        selecionado = self.tree_analytics.selection()
        if not selecionado:
            messagebox.showwarning("Aviso", "Selecione um cálculo na tabela para excluir.")
            return

        valores = self.tree_analytics.item(selecionado[0], "values")
        data_sel = valores[0]
        proc_sel = valores[3]

        if not messagebox.askyesno("Confirmar Exclusão", f"Deseja realmente apagar o registro do processo:\n{proc_sel}?"):
            return

        def _corresponde(d):
            dt_arq = str(d.get("data_hora", "")).split(" ")[0]
            pr_arq = str(d.get("processo", "")).strip() or "Sem número"
            return dt_arq == data_sel and pr_arq == proc_sel

        # Apaga na pasta local e na pasta de rede; senão o registro voltaria na próxima leitura.
        analytics_nash.excluir_registros(_corresponde)

        self.carregar_dados_analytics()
        messagebox.showinfo("Sucesso", "Registro removido com sucesso!")

    def enviar_resumo_telegram(self):
        def _worker():
            try:
                import requests

                TOKEN = ""
                CHAT_ID = ""

                pasta_base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
                caminho_env = os.path.join(pasta_base, ".env")

                if os.path.exists(caminho_env):
                    with open(caminho_env, "r", encoding="utf-8") as f:
                        for linha in f:
                            if linha.startswith("TELEGRAM_TOKEN="):
                                TOKEN = linha.split("=", 1)[1].strip()
                            elif linha.startswith("TELEGRAM_CHAT_ID="):
                                CHAT_ID = linha.split("=", 1)[1].strip()

                if not TOKEN or not CHAT_ID:
                    self.root.after(0, lambda: messagebox.showerror("Erro", "Chaves do Telegram não encontradas no .env!"))
                    return

                txt_processos = self.lbl_total_processos.cget("text").replace("\n", ": ")
                txt_creditos = self.lbl_total_creditos.cget("text").replace("\n", ": ")
                txt_evitado = self.lbl_total_evitado.cget("text").replace("\n", ": ")
                txt_perda = self.lbl_total_perda.cget("text").replace("\n", ": ")
                txt_custas = self.lbl_total_custas.cget("text").replace("\n", ": ")
                txt_sunk = self.lbl_total_sunk.cget("text").replace("\n", ": ")
                txt_hon = self.lbl_total_honorarios.cget("text").replace("\n", ": ")

                texto_msg = (
                    f"📊 *Resumo Gerencial - Nash System*\n"
                    f"Operador: {getpass.getuser()}\n"
                    f"Data: {datetime.now().strftime('%d/%m/%Y às %H:%M')}\n\n"
                    f"🔹 {txt_processos}\n"
                    f"🔵 {txt_creditos}\n"
                    f"🟢 {txt_evitado}\n"
                    f"🔴 {txt_perda}\n"
                    f"🔵 {txt_custas}\n"
                    f"🔴 {txt_sunk}\n"
                    f"🔵 {txt_hon}"
                )

                url = f"https://api.telegram.org/bot{TOKEN}/sendMessage"
                data = {'chat_id': CHAT_ID, 'text': texto_msg, 'parse_mode': 'Markdown'}

                resposta = requests.post(url, data=data)

                if resposta.status_code == 200:
                    self.root.after(0, lambda: messagebox.showinfo("Sucesso", "Resumo gerencial enviado ao grupo com sucesso!"))
                else:
                    self.root.after(0, lambda: messagebox.showerror("Erro", f"Falha ao enviar. Código: {resposta.status_code}"))

            except Exception as e:
                self.root.after(0, lambda: messagebox.showerror("Erro de Sistema", f"Ocorreu um erro:\n{str(e)}"))

        self.root.after(0, lambda: messagebox.showinfo("Enviando...", "Disparando resumo para o grupo do Telegram..."))
        threading.Thread(target=_worker, daemon=True).start()


if __name__ == "__main__":
    root = tk.Tk()
    style = ttk.Style()
    if 'clam' in style.theme_names():
        style.theme_use('clam')
    app = NashDataEntryGUI(root)
    root.mainloop()