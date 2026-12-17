import traceback
import tkinter as tk
import tkinter.messagebox as tkmb
import os
import re
import math

try:
    import customtkinter as ctk
    from tkinter import messagebox, ttk, filedialog
    import pandas as pd
    from openpyxl import load_workbook
    from openpyxl.cell.cell import MergedCell

    # Configuração visual padrão do Hub
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")

    # =======================================================
    # MÓDULO 1: SETOR DE PCP (CALCULADORA DE GRADE NA TELA)
    # =======================================================
    class JanelaPCP(ctk.CTkToplevel):
        def __init__(self, master):
            super().__init__(master)
            self.title("TEXAS FARM - Setor PCP (Calculadora de Grade)")
            self.geometry("1300x950")
            self.protocol("WM_DELETE_WINDOW", self.fechar_e_voltar)

            self.caminho_arquivo = None
            self.abas_disponiveis = {}
            self.lotes_na_aba = {}
            self.lista_cores_atual = []
            self.fixado = False

            self.tamanhos_alvo = [
                'PP', 'P', 'M', 'G', 'GG', 'XG', 'G1', 'G2', 'G3', 'G4',
                '2', '4', '6', '8', '10', '12', '14'
            ]

            # --- CABEÇALHO ---
            self.frame_topo = ctk.CTkFrame(self, fg_color="transparent")
            self.frame_topo.pack(pady=10, fill="x")

            self.btn_fixar = ctk.CTkButton(
                self.frame_topo, text="📌 PINAR JANELA",
                fg_color="#4a4a4a", command=self.alternar_fixar, width=150
            )
            self.btn_fixar.pack(side="left", padx=20)

            ctk.CTkLabel(
                self.frame_topo,
                text="📊 PAINEL DO PCP (CALCULADORA DE GRADE)",
                font=("Roboto", 20, "bold"), text_color="#3b8ed0"
            ).pack(side="left", expand=True)

            # --- CORPO PRINCIPAL ---
            self.frame_main = ctk.CTkScrollableFrame(self)
            self.frame_main.pack(pady=5, padx=20, fill="both", expand=True)

            self.frame_excel = ctk.CTkFrame(self.frame_main)
            self.frame_excel.pack(pady=5, fill="x", padx=5)

            self.btn_excel = ctk.CTkButton(
                self.frame_excel, text="📂 1. LER PLANILHA DE PRODUÇÃO",
                fg_color="#1D6F42", hover_color="#144d2e",
                command=self.importar_excel
            )
            self.btn_excel.pack(pady=10)

            self.frame_seletores = ctk.CTkFrame(self.frame_excel, fg_color="transparent")
            self.frame_seletores.pack(fill="x", padx=10, pady=5)

            self.menu_abas = ctk.CTkOptionMenu(
                self.frame_seletores, values=["-"],
                command=self.processar_aba_selecionada
            )
            self.menu_abas.grid(row=0, column=1, padx=5)

            self.entry_busca = ctk.CTkEntry(
                self.frame_seletores, placeholder_text="🔎 Buscar Lote...", width=150
            )
            self.entry_busca.grid(row=0, column=2, padx=5)
            self.entry_busca.bind("<KeyRelease>", self.filtrar_lotes)

            self.menu_lotes = ctk.CTkOptionMenu(
                self.frame_seletores, values=["-"],
                command=self.carregar_dados_lote, width=220
            )
            self.menu_lotes.grid(row=0, column=3, padx=5)

            self.frame_grades_input = ctk.CTkFrame(self.frame_main, fg_color="transparent")
            self.frame_grades_input.pack(pady=10, fill="x")
            self.entradas_grade = {}
            self.setup_grade_ui()

            self.btn_calc = ctk.CTkButton(
                self, text="2. CALCULAR E GERAR TABELA NA TELA",
                font=("Roboto", 18, "bold"), height=60,
                command=self.executar_grade_pcp, fg_color="#3b8ed0"
            )
            self.btn_calc.pack(pady=10)

            self.frame_res = ctk.CTkFrame(self)
            self.frame_res.pack(pady=5, padx=15, fill="both", expand=True)
            self.label_soma_total = ctk.CTkLabel(
                self.frame_res, text="TOTAL DO LOTE: 0 PEÇAS",
                font=("Roboto", 18, "bold")
            )
            self.label_soma_total.pack(pady=5)

            self.colunas = ("REF", "COR") + tuple(self.tamanhos_alvo) + ("TOTAL",)
            self.tabela = ttk.Treeview(self.frame_res, columns=self.colunas, show="headings")
            for col in self.colunas:
                self.tabela.heading(col, text=col)
                self.tabela.column(col, width=65, anchor="center")
            self.tabela.pack(fill="both", expand=True)

        def alternar_fixar(self):
            self.fixado = not self.fixado
            self.attributes("-topmost", self.fixado)
            self.btn_fixar.configure(fg_color="#2fa572" if self.fixado else "#4a4a4a")

        def fechar_e_voltar(self):
            self.master.deiconify()
            self.destroy()

        def setup_grade_ui(self):
            ctk.CTkLabel(
                self.frame_grades_input, text="ADULTO / PLUS",
                font=("Roboto", 11, "bold"), text_color="#3b8ed0"
            ).grid(row=0, column=0, columnspan=10, sticky="w", padx=5, pady=(5, 2))
            for i, tam in enumerate(self.tamanhos_alvo[:10]):
                ctk.CTkLabel(self.frame_grades_input, text=tam).grid(row=1, column=i, padx=6)
                self.entradas_grade[tam] = ctk.CTkEntry(self.frame_grades_input, width=52, justify="center")
                self.entradas_grade[tam].insert(0, "0")
                self.entradas_grade[tam].grid(row=2, column=i, padx=2, pady=2)

            ctk.CTkLabel(
                self.frame_grades_input, text="INFANTIL (2-14)",
                font=("Roboto", 11, "bold"), text_color="#3b8ed0"
            ).grid(row=3, column=0, columnspan=10, sticky="w", padx=5, pady=(10, 2))
            for i, tam in enumerate(self.tamanhos_alvo[10:]):
                ctk.CTkLabel(self.frame_grades_input, text=tam).grid(row=4, column=i, padx=6)
                self.entradas_grade[tam] = ctk.CTkEntry(self.frame_grades_input, width=52, justify="center")
                self.entradas_grade[tam].insert(0, "0")
                self.entradas_grade[tam].grid(row=5, column=i, padx=2, pady=2)

        def importar_excel(self):
            c = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
            if not c:
                return
            self.caminho_arquivo = c
            try:
                self.abas_disponiveis = pd.read_excel(c, sheet_name=None, header=None)
                n = list(self.abas_disponiveis.keys())
                self.menu_abas.configure(values=n if n else ["-"])
                if n:
                    self.menu_abas.set(n[0])
                    self.processar_aba_selecionada(n[0])
                messagebox.showinfo("Sucesso", "Planilha carregada e dados lidos com sucesso!")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao ler arquivo: {e}")

        def processar_aba_selecionada(self, n_aba):
            if n_aba not in self.abas_disponiveis:
                return
            df = self.abas_disponiveis[n_aba]
            self.lotes_na_aba = {}
            lote_at, dados_l, grade_lote = None, [], {t: 0 for t in self.tamanhos_alvo}

            for i, linha in df.iterrows():
                l_str = " ".join([str(val).upper() for val in linha.values if pd.notna(val)])
                if "LOTE:" in l_str:
                    # Salva lote anterior se não houver linha TOTAL entre dois lotes
                    if lote_at and dados_l:
                        self.lotes_na_aba[lote_at] = {"itens": dados_l, "aba": n_aba, "grade": grade_lote}

                    if pd.notna(linha[0]) and "LOTE:" in str(linha[0]).upper():
                        lote_at = str(linha[0]).strip().upper()
                    elif len(linha) > 1 and pd.notna(linha[1]) and "LOTE:" in str(linha[1]).upper():
                        lote_at = str(linha[1]).strip().upper()
                    else:
                        lote_at = next(
                            (str(val).strip().upper() for val in linha.values if pd.notna(val) and "LOTE:" in str(val).upper()),
                            None
                        )

                    dados_l, grade_lote = [], {t: 0 for t in self.tamanhos_alvo}

                    # Lê a grade da coluna E (índice 4) sem invadir o próximo lote
                    for r in range(i, min(i + 20, len(df))):
                        if r > i:
                            r_str = " ".join([str(v).upper() for v in df.iloc[r].values if pd.notna(v)])
                            if "LOTE:" in r_str:
                                break
                        celula_e = str(df.iloc[r, 4]).upper() if len(df.columns) > 4 and pd.notna(df.iloc[r, 4]) else ""
                        for t in self.tamanhos_alvo:
                            m = re.search(rf"\b{t}\b\s*[=:]\s*(\d+)", celula_e)
                            if m and grade_lote[t] == 0:
                                grade_lote[t] = int(m.group(1))
                    continue

                if "TOTAL" in l_str and lote_at:
                    self.lotes_na_aba[lote_at] = {"itens": dados_l, "aba": n_aba, "grade": grade_lote}
                    lote_at = None
                    continue

                if lote_at and len(linha) > 2 and pd.notna(linha[1]) and pd.notna(linha[2]):
                    cor = str(linha[1]).strip()
                    if cor.upper() in ["COR", "ROLOS", "QUANT/PEÇAS", "QUANTIDADE", "TOTAL", "NAN", "NONE"]:
                        continue

                    try:
                        qtd = int(float(str(linha[2]).replace(',', '.')))
                    except Exception:
                        continue

                    try:
                        rolos_qte = int(float(str(linha[0]).replace(',', '.'))) if pd.notna(linha[0]) else 0
                    except Exception:
                        rolos_qte = 0

                    ref_val = str(linha[3]).strip() if len(linha) > 3 and pd.notna(linha[3]) else "Sem Ref"
                    if ref_val.upper() in ["NAN", "NONE", ""]:
                        ref_val = "Sem Ref"

                    dados_l.append({
                        'rolos': rolos_qte,
                        'cor': cor,
                        'ref': ref_val,
                        'total': qtd
                    })

            if lote_at and dados_l:
                self.lotes_na_aba[lote_at] = {"itens": dados_l, "aba": n_aba, "grade": grade_lote}

            if self.lotes_na_aba:
                n = list(self.lotes_na_aba.keys())
                self.menu_lotes.configure(values=n)
                self.menu_lotes.set(n[0])
                self.carregar_dados_lote(n[0])
            else:
                self.menu_lotes.configure(values=["-"])
                self.menu_lotes.set("-")
                self.lista_cores_atual = []
                for tam in self.tamanhos_alvo:
                    self.entradas_grade[tam].delete(0, 'end')
                    self.entradas_grade[tam].insert(0, "0")
                self.tabela.delete(*self.tabela.get_children())
                self.label_soma_total.configure(text="TOTAL DO LOTE: 0 PEÇAS")

        def carregar_dados_lote(self, n):
            if n == "-":
                return
            l = self.lotes_na_aba.get(n)
            if not l:
                return

            # Zera todos os campos antes de preencher a grade do lote atual
            for tam in self.tamanhos_alvo:
                self.entradas_grade[tam].delete(0, 'end')
                self.entradas_grade[tam].insert(0, "0")

            self.lista_cores_atual = l["itens"]

            for tam, qtd in l["grade"].items():
                if qtd > 0:
                    self.entradas_grade[tam].delete(0, 'end')
                    self.entradas_grade[tam].insert(0, str(qtd))

            self.tabela.delete(*self.tabela.get_children())
            soma_tot = sum(i['total'] for i in self.lista_cores_atual)
            self.label_soma_total.configure(text=f"TOTAL DO LOTE: {soma_tot} PEÇAS")

        def filtrar_lotes(self, e):
            t = self.entry_busca.get().upper()
            f = [l for l in self.lotes_na_aba.keys() if t in l]
            self.menu_lotes.configure(values=f if f else ["-"])
            if f:
                self.menu_lotes.set(f[0])
                self.carregar_dados_lote(f[0])
            else:
                self.menu_lotes.set("-")
                self.lista_cores_atual = []
                self.tabela.delete(*self.tabela.get_children())
                self.label_soma_total.configure(text="TOTAL DO LOTE: 0 PEÇAS")

        def executar_grade_pcp(self):
            if not self.lista_cores_atual:
                return
            try:
                pesos = {k: int(v.get().strip() or 0) for k, v in self.entradas_grade.items()}
                soma_g = sum(pesos.values())
                if soma_g == 0:
                    messagebox.showwarning("Atenção", "Informe ao menos um peso maior que zero na grade.")
                    return

                self.tabela.delete(*self.tabela.get_children())
                soma_verificacao_total = 0

                for item in self.lista_cores_atual:
                    total_cor = item['total']

                    ref_bruta = str(item['ref']).strip()
                    if not ref_bruta or ref_bruta.lower() in ["nan", "none", "sem ref"]:
                        refs = ["Sem Ref"]
                    else:
                        refs = [r.strip() for r in ref_bruta.split('/') if r.strip()]

                    div = len(refs) if len(refs) > 0 else 1

                    totais_lote_cor = {t: 0 for t in self.tamanhos_alvo}
                    fracoes_lote_cor = {}
                    acum_lote_cor = 0

                    for tam, p in pesos.items():
                        if p > 0:
                            calc = (total_cor * p) / soma_g
                            totais_lote_cor[tam] = math.floor(calc)
                            fracoes_lote_cor[tam] = calc - math.floor(calc)
                            acum_lote_cor += math.floor(calc)

                    # Método do Maior Resto apenas nos tamanhos ativos (fecha 100% do planejado)
                    sobra_lote_cor = total_cor - acum_lote_cor
                    if sobra_lote_cor > 0:
                        tamanhos_ativos = [t for t, p in pesos.items() if p > 0]
                        if tamanhos_ativos:
                            tams_ord = sorted(
                                tamanhos_ativos,
                                key=lambda x: fracoes_lote_cor.get(x, 0),
                                reverse=True
                            )
                            idx_sobra = 0
                            while sobra_lote_cor > 0:
                                tamanho_alvo = tams_ord[idx_sobra % len(tams_ord)]
                                totais_lote_cor[tamanho_alvo] += 1
                                sobra_lote_cor -= 1
                                idx_sobra += 1

                    # Rateio (Split) exato entre múltiplas referências separadas por "/"
                    for idx, ref in enumerate(refs):
                        totais_ref = {}
                        soma_pecas_desta_ref = 0

                        for tam in self.tamanhos_alvo:
                            val_tam = totais_lote_cor.get(tam, 0)
                            if val_tam > 0:
                                base_tam = val_tam // div
                                resto_tam = val_tam % div
                                distribuido = base_tam + (1 if idx < resto_tam else 0)
                                totais_ref[tam] = distribuido
                                soma_pecas_desta_ref += distribuido
                            else:
                                totais_ref[tam] = 0

                        self.tabela.insert(
                            "", "end",
                            values=[ref, item['cor']] + [totais_ref.get(t, 0) for t in self.tamanhos_alvo] + [soma_pecas_desta_ref]
                        )
                        soma_verificacao_total += soma_pecas_desta_ref

                self.label_soma_total.configure(text=f"TOTAL CALCULADO: {soma_verificacao_total} PEÇAS")
            except Exception:
                messagebox.showerror("Erro de Cálculo", traceback.format_exc())

    # =======================================================
    # MÓDULO 2: SETOR ALMOXARIFADO (ESTOQUE)
    # =======================================================
    class JanelaEstoque(ctk.CTkToplevel):
        def __init__(self, master):
            super().__init__(master)
            self.title("TEXAS FARM - Setor Almoxarifado/Estoque")
            self.geometry("1000x750")
            self.protocol("WM_DELETE_WINDOW", self.fechar_e_voltar)

            self.arquivo_memoria = r"Z:\TXF\Software_PCP_TexasFarm\historico_lotes_mt.txt"
            self.caminho_arquivo = None
            self.lotes_processados_agora = set()
            self.novo_estoque_calculado = {}

            self.frame_topo = ctk.CTkFrame(self, fg_color="transparent")
            self.frame_topo.pack(pady=10, fill="x")
            ctk.CTkLabel(
                self.frame_topo, text="📦 PAINEL DO ALMOXARIFADO",
                font=("Roboto", 20, "bold"), text_color="#d08d3b"
            ).pack()

            self.frame_controles = ctk.CTkFrame(self)
            self.frame_controles.pack(pady=5, padx=20, fill="x")
            ctk.CTkButton(self.frame_controles, text="📂 1. ABRIR PLANILHA", command=self.importar_excel, fg_color="#1D6F42").pack(side="left", padx=5, pady=10)
            ctk.CTkButton(self.frame_controles, text="🔄 2. ESTOQUE ATUAL", command=self.ver_estoque, fg_color="#2fa572").pack(side="left", padx=5, pady=10)
            ctk.CTkButton(self.frame_controles, text="🧵 3. ATUALIZAR ESTOQUE", command=self.calcular_saldo, fg_color="#1f538d").pack(side="left", padx=5, pady=10)
            self.btn_confirmar = ctk.CTkButton(
                self.frame_controles, text="✔️ 4. CONFIRMAR E SALVAR NO EXCEL",
                command=self.salvar_historico_e_excel, fg_color="#8b0000", state="disabled"
            )
            self.btn_confirmar.pack(side="left", padx=5, pady=10)

            self.frame_seletores_est = ctk.CTkFrame(self)
            self.frame_seletores_est.pack(pady=5, padx=20, fill="x")

            ctk.CTkLabel(self.frame_seletores_est, text="Aba do Lote:").grid(row=0, column=0, padx=5, pady=5)
            self.menu_aba_lote = ctk.CTkOptionMenu(self.frame_seletores_est, values=["-"])
            self.menu_aba_lote.grid(row=0, column=1, padx=5, pady=5)

            ctk.CTkLabel(self.frame_seletores_est, text="Aba do Estoque:").grid(row=0, column=2, padx=5, pady=5)
            self.menu_aba_est = ctk.CTkOptionMenu(self.frame_seletores_est, values=["-"])
            self.menu_aba_est.grid(row=0, column=3, padx=5, pady=5)

            self.lbl_status = ctk.CTkLabel(self, text="Selecione a planilha...", text_color="gray")
            self.lbl_status.pack(pady=5)

            self.frame_tabela = ctk.CTkFrame(self)
            self.frame_tabela.pack(fill="both", expand=True, padx=20, pady=10)
            self.tabela = ttk.Treeview(self.frame_tabela, show="headings")
            self.tabela.pack(fill="both", expand=True)

        def fechar_e_voltar(self):
            self.master.deiconify()
            self.destroy()

        def _obter_caminho_memoria(self):
            pasta_rede = os.path.dirname(self.arquivo_memoria)
            if pasta_rede:
                try:
                    os.makedirs(pasta_rede, exist_ok=True)
                    return self.arquivo_memoria
                except Exception:
                    pass
            if self.caminho_arquivo:
                pasta_local = os.path.dirname(self.caminho_arquivo)
                if pasta_local:
                    return os.path.join(pasta_local, "historico_lotes_mt_local.txt")
            return "historico_lotes_mt_local.txt"

        def importar_excel(self):
            c = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
            if not c:
                return
            self.caminho_arquivo = c
            self.lbl_status.configure(text=f"Carregado: {os.path.basename(c)}", text_color="white")
            try:
                xl = pd.ExcelFile(c)
                nomes_abas = xl.sheet_names
                self.menu_aba_lote.configure(values=nomes_abas if nomes_abas else ["-"])
                self.menu_aba_est.configure(values=nomes_abas if nomes_abas else ["-"])

                if nomes_abas:
                    sel_lote = next((s for s in nomes_abas if any(x in s.upper() for x in ["LOTE", "PROGRAMA", "PRODU", "CORTES"])), nomes_abas[0])
                    sel_est = next((s for s in nomes_abas if any(x in s.upper() for x in ["REFER", "ROLO", "ESTOQUE", "CONTROLE", "MOLETOM", "MALHA"])), nomes_abas[0])
                    self.menu_aba_lote.set(sel_lote)
                    self.menu_aba_est.set(sel_est)
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao ler as abas do arquivo: {e}")

        def extrair_estoque(self):
            if not self.caminho_arquivo:
                return None
            aba_est = self.menu_aba_est.get()
            if aba_est == "-":
                return None
            try:
                df = pd.read_excel(self.caminho_arquivo, sheet_name=aba_est, header=None)
                estoque = {}
                cc, cq = -1, -1

                for _, row in df.iterrows():
                    for c_idx, val in enumerate(row):
                        v = str(val).strip().upper()
                        if v in ("COR", "CORES"):
                            cc = c_idx
                        if any(k in v for k in ("QTE", "ROLO", "QTD", "QUANT")):
                            cq = c_idx
                    if cc != -1 and cq != -1:
                        break

                if cc == -1 or cq == -1:
                    messagebox.showerror("Erro", "Colunas COR e QTD não identificadas na aba selecionada.")
                    return None

                for _, row in df.iterrows():
                    if pd.isna(row[cc]):
                        continue
                    cor_bruta = str(row[cc]).upper()
                    cor_limpa = re.sub(r'\(.*?\)', '', cor_bruta).strip()
                    if cor_limpa in ["COR", "NAN", "NONE", "", "TOTAL"]:
                        continue
                    try:
                        v = str(row[cq]).replace(',', '.').strip()
                        if v.upper() not in ["NAN", "NONE", ""]:
                            estoque[cor_limpa] = float(v)
                    except Exception:
                        pass
                return estoque
            except PermissionError:
                messagebox.showerror("Erro", "O Excel está aberto! Feche o arquivo para prosseguir.")
                return None
            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao ler estoque: {e}")
                return None

        def ver_estoque(self):
            est = self.extrair_estoque()
            if not est:
                return

            self.tabela.delete(*self.tabela.get_children())
            self.tabela["columns"] = ("COR", "QTD SALVA NO EXCEL")
            for c in self.tabela["columns"]:
                self.tabela.heading(c, text=c)
                self.tabela.column(c, anchor="center")

            total = 0.0
            for cor, q in est.items():
                self.tabela.insert("", "end", values=(cor, q))
                total += q
            self.tabela.insert("", "end", values=("TOTAL GERAL", total))
            self.lbl_status.configure(text="Estoque atualizado em tempo real da planilha!", text_color="#2fa572")

        def calcular_saldo(self):
            est = self.extrair_estoque()
            if not est:
                return

            aba_lote = self.menu_aba_lote.get()
            if aba_lote == "-":
                return

            df_lote = pd.read_excel(self.caminho_arquivo, sheet_name=aba_lote, header=None)
            cons, ign = {}, set()

            caminho_mem = self._obter_caminho_memoria()
            try:
                if os.path.exists(caminho_mem):
                    with open(caminho_mem, "r", encoding="utf-8") as f:
                        ign = set(line.strip() for line in f if line.strip())
            except Exception:
                pass

            l_at, self.lotes_processados_agora, cores_erro = None, set(), []
            for _, linha in df_lote.iterrows():
                l_str = " ".join([str(val).upper() for val in linha.values if pd.notna(val)])
                if "LOTE:" in l_str:
                    for cel in linha.values:
                        if pd.notna(cel) and "LOTE:" in str(cel).upper():
                            l_at = str(cel).strip().upper()
                            break
                    continue
                if "TOTAL" in l_str:
                    l_at = None
                    continue

                if l_at and "MT" in l_at and l_at not in ign and len(linha) > 1:
                    if pd.isna(linha[1]):
                        continue
                    cor_bruta = str(linha[1]).upper()
                    cor_limpa = re.sub(r'\(.*?\)', '', cor_bruta).strip()
                    if cor_limpa in ["COR", "NAN", "NONE", "", "TOTAL"]:
                        continue
                    if cor_limpa not in est:
                        if cor_limpa not in cores_erro:
                            cores_erro.append(cor_limpa)
                        continue

                    self.lotes_processados_agora.add(l_at)
                    try:
                        r = float(str(linha[0]).replace(',', '.').strip())
                        if not pd.isna(r) and r > 0:
                            cons[cor_limpa] = cons.get(cor_limpa, 0.0) + r
                    except Exception:
                        pass

            if cores_erro:
                messagebox.showwarning(
                    "Cores Ausentes",
                    "Ignoradas por não estarem no Estoque:\n\n" + "\n".join(cores_erro)
                )

            self.tabela.delete(*self.tabela.get_children())
            self.tabela["columns"] = ("COR", "INI", "CONS", "NOVO SALDO")
            for c in self.tabela["columns"]:
                self.tabela.heading(c, text=c)
                self.tabela.column(c, anchor="center")

            d_t = []
            self.novo_estoque_calculado = {}
            for cor in sorted(set(list(est.keys()) + list(cons.keys()))):
                q_i, q_c = est.get(cor, 0.0), cons.get(cor, 0.0)
                if q_i > 0 or q_c > 0:
                    novo_saldo = q_i - q_c
                    self.tabela.insert("", "end", values=(cor, q_i, q_c, novo_saldo))
                    d_t.append(novo_saldo)
                    self.novo_estoque_calculado[cor] = novo_saldo

            if self.lotes_processados_agora and self.novo_estoque_calculado:
                self.tabela.insert("", "end", values=("TOTAL GERAL", "", "", sum(d_t)))
                self.btn_confirmar.configure(state="normal")
                self.lbl_status.configure(
                    text="Saldos prontos! Clique em CONFIRMAR para gravar no Excel.",
                    text_color="#d08d3b"
                )
            else:
                self.btn_confirmar.configure(state="disabled")
                self.lbl_status.configure(
                    text="Nenhum lote MT pendente para baixa.",
                    text_color="gray"
                )

        def salvar_historico_e_excel(self):
            if not self.lotes_processados_agora or not self.novo_estoque_calculado:
                return
            if messagebox.askyesno("Confirmar e Salvar", "Deseja gravar o novo estoque na planilha e salvar o histórico TXT?"):
                try:
                    wb = load_workbook(self.caminho_arquivo)
                    aba_est = self.menu_aba_est.get()
                    if aba_est not in wb.sheetnames:
                        raise Exception("Aba de Estoque selecionada inválida.")

                    ws = wb[aba_est]
                    cc, cq, header_row = -1, -1, 1

                    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True)):
                        for c_idx, val in enumerate(row):
                            v = str(val).strip().upper() if val else ""
                            if v in ("COR", "CORES"):
                                cc = c_idx
                            if any(k in v for k in ("QTE", "ROLO", "QTD", "QUANT")):
                                cq = c_idx
                        if cc != -1 and cq != -1:
                            header_row = r_idx + 1
                            break

                    if cc == -1 or cq == -1:
                        raise Exception("Colunas COR e QTD não identificadas.")

                    soma_total_excel = 0.0
                    linha_total = None

                    for row in ws.iter_rows(min_row=header_row + 1):
                        cor_bruta = str(row[cc].value).upper() if row[cc].value else ""
                        cor_limpa = re.sub(r'\(.*?\)', '', cor_bruta).strip()

                        if cor_limpa in self.novo_estoque_calculado and not isinstance(row[cq], MergedCell):
                            row[cq].value = self.novo_estoque_calculado[cor_limpa]

                        if cor_limpa == "TOTAL" and not isinstance(row[cq], MergedCell):
                            linha_total = row
                        elif row[cq].value is not None and not isinstance(row[cq], MergedCell):
                            try:
                                soma_total_excel += float(str(row[cq].value).replace(',', '.'))
                            except Exception:
                                pass

                    if linha_total:
                        linha_total[cq].value = soma_total_excel

                    wb.save(self.caminho_arquivo)

                    caminho_mem = self._obter_caminho_memoria()
                    with open(caminho_mem, "a", encoding="utf-8") as f:
                        for l in sorted(self.lotes_processados_agora):
                            f.write(l + "\n")

                    self.btn_confirmar.configure(state="disabled")
                    self.lotes_processados_agora.clear()
                    self.novo_estoque_calculado.clear()

                    self.lbl_status.configure(
                        text="Estoque, Total e Histórico salvos com sucesso!",
                        text_color="#1D6F42"
                    )
                    messagebox.showinfo("Sucesso", "Estoque gravado no Excel com TOTAL atualizado!")
                    self.ver_estoque()

                except PermissionError:
                    messagebox.showerror(
                        "Erro Crítico",
                        "O Excel está ABERTO! Você precisa fechar o arquivo antes de tentar gravar."
                    )
                except Exception:
                    messagebox.showerror("Erro de Gravação", traceback.format_exc())

    # =======================================================
    # LAUNCHER HUB
    # =======================================================
    class LauncherTexasFarm(ctk.CTk):
        def __init__(self):
            super().__init__()
            self.title("TEXAS FARM - ERP Hub")
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            self.geometry(f"500x400+{(sw - 500) // 2}+{(sh - 400) // 2}")
            ctk.CTkLabel(self, text="TEXAS FARM", font=("Roboto", 28, "bold")).pack(pady=(40, 5))
            ctk.CTkButton(self, text="⚙️ PCP", height=70, width=300, command=self.abrir_pcp).pack(pady=10)
            ctk.CTkButton(self, text="📦 ESTOQUE", height=70, width=300, fg_color="#d08d3b", command=self.abrir_estoque).pack(pady=10)

        def abrir_pcp(self):
            self.withdraw()
            JanelaPCP(self)

        def abrir_estoque(self):
            self.withdraw()
            JanelaEstoque(self)

    if __name__ == "__main__":
        LauncherTexasFarm().mainloop()

except Exception:
    root = tk.Tk()
    root.withdraw()
    tkmb.showerror("Erro Fatal", traceback.format_exc())
