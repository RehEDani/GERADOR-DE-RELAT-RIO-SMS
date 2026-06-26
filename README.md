# GERADOR-DE-RELAT-RIO-SMS
Esse relatório traz um resumo completo do disparo de SMS, usando as informações do print da plataforma para montar um Excel organizado.
import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from PIL import Image, ImageTk, ImageOps, ImageEnhance
import pytesseract

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


# CAMINHO DO TESSERACT NO WINDOWS
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"


class GeradorRelatorioSMS:
    def __init__(self, root):
        self.root = root
        self.root.title("Gerador de Relatório de Disparos")
        self.root.geometry("1250x760")
        self.root.configure(bg="#f3f4f6")

        self.imagem_path = None
        self.imagem_preview = None

        self.dados = {
            "campanha": "",
            "tipo_envio": "",
            "abordagem": "Única",
            "inicio": "",
            "termino": "",
            "status": "",
            "mensagens": "",
            "respostas": "",
            "cobradas": "",
            "custo_total": "",
            "observacao": "Dados extraídos da plataforma Disparo Pro",
            "status_detalhado": {
                "Enviada": "",
                "Entregue": "",
                "Falhada": "",
                "Não Entregável": "",
                "Rejeitada": "",
                "Sem Saldo": "",
                "Resposta": ""
            }
        }

        self.criar_interface()

    def criar_interface(self):
        titulo = tk.Label(
            self.root,
            text="Gerador de Relatório de Envios SMS",
            font=("Arial", 18, "bold"),
            bg="#f3f4f6",
            fg="#111827"
        )
        titulo.pack(pady=10)

        frame_topo = tk.Frame(self.root, bg="#f3f4f6")
        frame_topo.pack(fill="x", padx=15, pady=5)

        tk.Label(
            frame_topo,
            text="Tipo de Disparo:",
            font=("Arial", 10, "bold"),
            bg="#f3f4f6"
        ).grid(row=0, column=0, padx=5, pady=5, sticky="w")

        self.entry_tipo_envio = tk.Entry(frame_topo, width=20)
        self.entry_tipo_envio.grid(row=0, column=1, padx=5, pady=5)
        self.entry_tipo_envio.insert(0, "SMS")

        tk.Label(
            frame_topo,
            text="Nome da Campanha:",
            font=("Arial", 10, "bold"),
            bg="#f3f4f6"
        ).grid(row=0, column=2, padx=5, pady=5, sticky="w")

        self.entry_campanha = tk.Entry(frame_topo, width=35)
        self.entry_campanha.grid(row=0, column=3, padx=5, pady=5)

        tk.Label(
            frame_topo,
            text="Abordagem:",
            font=("Arial", 10, "bold"),
            bg="#f3f4f6"
        ).grid(row=0, column=4, padx=5, pady=5, sticky="w")

        self.entry_abordagem = tk.Entry(frame_topo, width=18)
        self.entry_abordagem.grid(row=0, column=5, padx=5, pady=5)
        self.entry_abordagem.insert(0, "Única")

        btn_img = tk.Button(
            frame_topo,
            text="Selecionar Imagem",
            command=self.selecionar_imagem,
            bg="#2563eb",
            fg="white",
            font=("Arial", 10, "bold"),
            width=18
        )
        btn_img.grid(row=0, column=6, padx=8, pady=5)

        btn_ler = tk.Button(
            frame_topo,
            text="Ler Imagem",
            command=self.ler_imagem,
            bg="#16a34a",
            fg="white",
            font=("Arial", 10, "bold"),
            width=15
        )
        btn_ler.grid(row=0, column=7, padx=5, pady=5)

        btn_excel = tk.Button(
            frame_topo,
            text="Gerar Excel",
            command=self.gerar_excel,
            bg="#ea580c",
            fg="white",
            font=("Arial", 10, "bold"),
            width=15
        )
        btn_excel.grid(row=0, column=8, padx=5, pady=5)

        frame_principal = tk.Frame(self.root, bg="#f3f4f6")
        frame_principal.pack(fill="both", expand=True, padx=15, pady=10)

        frame_esquerda = tk.LabelFrame(
            frame_principal,
            text="Imagem selecionada",
            bg="#f3f4f6",
            font=("Arial", 10, "bold")
        )
        frame_esquerda.pack(side="left", fill="both", expand=True, padx=5, pady=5)

        self.label_imagem = tk.Label(
            frame_esquerda,
            text="Nenhuma imagem selecionada",
            bg="white",
            fg="#6b7280",
            font=("Arial", 11)
        )
        self.label_imagem.pack(fill="both", expand=True, padx=10, pady=10)

        frame_direita = tk.LabelFrame(
            frame_principal,
            text="Dados do Relatório",
            bg="#f3f4f6",
            font=("Arial", 10, "bold")
        )
        frame_direita.pack(side="right", fill="both", expand=True, padx=5, pady=5)

        self.criar_campos(frame_direita)
        self.criar_tabelas(frame_direita)

    def criar_campos(self, parent):
        frame = tk.Frame(parent, bg="#f3f4f6")
        frame.pack(fill="x", padx=10, pady=10)

        self.campos_gerais = {}

        campos_gerais = [
            ("Início", "inicio"),
            ("Término", "termino"),
            ("Status", "status"),
            ("Mensagens", "mensagens"),
            ("Respostas", "respostas"),
            ("Cobradas", "cobradas"),
            ("Custo Total", "custo_total"),
            ("Observação", "observacao")
        ]

        for i, (label, chave) in enumerate(campos_gerais):
            linha = i // 2
            coluna = 0 if i % 2 == 0 else 2

            tk.Label(
                frame,
                text=f"{label}:",
                font=("Arial", 9, "bold"),
                bg="#f3f4f6"
            ).grid(row=linha, column=coluna, padx=5, pady=4, sticky="w")

            entry = tk.Entry(frame, width=28)
            entry.grid(row=linha, column=coluna + 1, padx=5, pady=4)

            self.campos_gerais[chave] = entry

        frame_status = tk.LabelFrame(
            parent,
            text="Status Detalhado",
            bg="#f3f4f6",
            font=("Arial", 9, "bold")
        )
        frame_status.pack(fill="x", padx=10, pady=5)

        self.campos_status = {}

        campos_status = [
            ("Enviada", "Enviada"),
            ("Entregue", "Entregue"),
            ("Falhada", "Falhada"),
            ("Não Entregável", "Não Entregável"),
            ("Rejeitada", "Rejeitada"),
            ("Sem Saldo", "Sem Saldo"),
            ("Resposta", "Resposta")
        ]

        for i, (label, chave) in enumerate(campos_status):
            linha = i // 2
            coluna = 0 if i % 2 == 0 else 2

            tk.Label(
                frame_status,
                text=f"{label}:",
                font=("Arial", 9, "bold"),
                bg="#f3f4f6"
            ).grid(row=linha, column=coluna, padx=5, pady=4, sticky="w")

            entry = tk.Entry(frame_status, width=18)
            entry.grid(row=linha, column=coluna + 1, padx=5, pady=4)

            self.campos_status[chave] = entry

        btn_atualizar = tk.Button(
            parent,
            text="Atualizar Prévia",
            command=self.atualizar_dados_pelos_campos,
            bg="#374151",
            fg="white",
            font=("Arial", 9, "bold"),
            width=18
        )
        btn_atualizar.pack(pady=8)

    def criar_tabelas(self, parent):
        frame_tabela = tk.LabelFrame(
            parent,
            text="Prévia da aba Dados",
            bg="#f3f4f6",
            font=("Arial", 9, "bold")
        )
        frame_tabela.pack(fill="x", padx=10, pady=5)

        colunas = (
            "Campanha",
            "Abordagem",
            "Início",
            "Término",
            "Status",
            "Mensagens",
            "Respostas",
            "Cobradas",
            "Custo Total",
            "Tipo de Envio",
            "Observação"
        )

        self.tabela_dados = ttk.Treeview(
            frame_tabela,
            columns=colunas,
            show="headings",
            height=3
        )

        for col in colunas:
            self.tabela_dados.heading(col, text=col)
            self.tabela_dados.column(col, width=105, anchor="center")

        self.tabela_dados.pack(fill="x", padx=5, pady=5)

        frame_status = tk.LabelFrame(
            parent,
            text="Prévia da aba Status_Detalhado",
            bg="#f3f4f6",
            font=("Arial", 9, "bold")
        )
        frame_status.pack(fill="x", padx=10, pady=5)

        colunas_status = (
            "Campanha",
            "Abordagem",
            "Enviada",
            "Entregue",
            "Falhada",
            "Não Entregável",
            "Rejeitada",
            "Sem Saldo",
            "Resposta"
        )

        self.tabela_status = ttk.Treeview(
            frame_status,
            columns=colunas_status,
            show="headings",
            height=3
        )

        for col in colunas_status:
            self.tabela_status.heading(col, text=col)
            self.tabela_status.column(col, width=115, anchor="center")

        self.tabela_status.pack(fill="x", padx=5, pady=5)

    def selecionar_imagem(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o print do relatório",
            filetypes=[
                ("Imagens", "*.png *.jpg *.jpeg *.bmp"),
                ("Todos os arquivos", "*.*")
            ]
        )

        if not caminho:
            return

        self.imagem_path = caminho
        self.mostrar_imagem(caminho)

    def mostrar_imagem(self, caminho):
        img = Image.open(caminho)
        img.thumbnail((560, 520))

        self.imagem_preview = ImageTk.PhotoImage(img)
        self.label_imagem.configure(image=self.imagem_preview, text="", bg="white")
        self.label_imagem.image = self.imagem_preview

    def preparar_imagem_ocr(self, caminho):
        img = Image.open(caminho)

        if img.mode != "RGB":
            img = img.convert("RGB")

        largura, altura = img.size
        img = img.resize((largura * 2, altura * 2))

        img = ImageOps.grayscale(img)
        img = ImageEnhance.Contrast(img).enhance(1.8)
        img = ImageEnhance.Sharpness(img).enhance(2.0)

        return img

    def ler_imagem(self):
        if not self.imagem_path:
            messagebox.showwarning("Atenção", "Selecione uma imagem primeiro.")
            return

        campanha = self.entry_campanha.get().strip()
        tipo_envio = self.entry_tipo_envio.get().strip()
        abordagem = self.entry_abordagem.get().strip()

        if not campanha:
            messagebox.showwarning("Atenção", "Preencha o Nome da Campanha.")
            return

        if not tipo_envio:
            messagebox.showwarning("Atenção", "Preencha o Tipo de Disparo.")
            return

        if not abordagem:
            abordagem = "Única"

        try:
            img_original = Image.open(self.imagem_path)
            img_tratada = self.preparar_imagem_ocr(self.imagem_path)

            textos_ocr = []

            try:
                textos_ocr.append(
                    pytesseract.image_to_string(img_original, lang="por")
                )
            except:
                textos_ocr.append(
                    pytesseract.image_to_string(img_original)
                )

            try:
                textos_ocr.append(
                    pytesseract.image_to_string(
                        img_tratada,
                        lang="por",
                        config="--psm 6"
                    )
                )
            except:
                textos_ocr.append(
                    pytesseract.image_to_string(
                        img_tratada,
                        config="--psm 6"
                    )
                )

            texto = "\n".join(textos_ocr)

            self.dados["campanha"] = campanha
            self.dados["tipo_envio"] = tipo_envio
            self.dados["abordagem"] = abordagem

            self.extrair_dados(texto)
            self.preencher_campos()
            self.atualizar_tabelas()

            messagebox.showinfo(
                "Sucesso",
                "Imagem lida. Confira os campos antes de gerar o Excel."
            )

        except Exception as e:
            messagebox.showerror(
                "Erro ao ler imagem",
                f"Não foi possível ler a imagem.\n\nErro: {e}\n\n"
                "Confira se o Tesseract está instalado."
            )

    def normalizar_texto(self, texto):
        texto = texto.replace("\n", " ")
        texto = re.sub(r"\s+", " ", texto)
        return texto.strip()

    def extrair_status(self, texto, nomes):
        for nome in nomes:
            padrao = rf"{nome}\s*\(?\s*([\d\.\,]+)\s*\)?"
            busca = re.search(padrao, texto, re.IGNORECASE)

            if busca:
                return busca.group(1)

        return ""

    def extrair_dados(self, texto):
        texto_limpo = self.normalizar_texto(texto)

        self.dados["status_detalhado"]["Enviada"] = self.extrair_status(
            texto_limpo,
            ["Enviada", "Enviado"]
        )

        self.dados["status_detalhado"]["Entregue"] = self.extrair_status(
            texto_limpo,
            ["Entregue"]
        )

        self.dados["status_detalhado"]["Falhada"] = self.extrair_status(
            texto_limpo,
            ["Falhada", "Falha", "Falhado"]
        )

        self.dados["status_detalhado"]["Não Entregável"] = self.extrair_status(
            texto_limpo,
            ["Não Entregável", "Nao Entregavel", "Não Entregavel", "Nao Entregável"]
        )

        self.dados["status_detalhado"]["Rejeitada"] = self.extrair_status(
            texto_limpo,
            ["Rejeitada", "Rejeitado"]
        )

        self.dados["status_detalhado"]["Sem Saldo"] = self.extrair_status(
            texto_limpo,
            ["Sem Saldo"]
        )

        self.dados["status_detalhado"]["Resposta"] = self.extrair_status(
            texto_limpo,
            ["Resposta", "Respostas"]
        )

        datas = re.findall(
            r"\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}(?::\d{2})?",
            texto_limpo
        )

        if len(datas) >= 1:
            self.dados["inicio"] = datas[0]

        if len(datas) >= 2:
            self.dados["termino"] = datas[1]

        if re.search(r"Completa", texto_limpo, re.IGNORECASE):
            self.dados["status"] = "Completa"
        elif re.search(r"Enviando", texto_limpo, re.IGNORECASE):
            self.dados["status"] = "Enviando"
        elif re.search(r"Finalizada", texto_limpo, re.IGNORECASE):
            self.dados["status"] = "Finalizada"

        encontrou_linha_resumo = False

        linhas = texto.splitlines()

        for linha in linhas:
            linha_limpa = self.normalizar_texto(linha)

            if not linha_limpa:
                continue

            tem_status = re.search(
                r"(Completa|Enviando|Finalizada)",
                linha_limpa,
                re.IGNORECASE
            )

            tem_valor = re.search(
                r"R\$\s*[\d\.\,]+",
                linha_limpa,
                re.IGNORECASE
            )

            if tem_status and tem_valor:
                status_encontrado = tem_status.group(1)

                trecho_depois_status = linha_limpa[tem_status.end():]
                trecho_antes_valor = re.split(
                    r"R\$\s*[\d\.\,]+",
                    trecho_depois_status,
                    flags=re.IGNORECASE
                )[0]

                numeros = re.findall(r"\d[\d\.\,]*", trecho_antes_valor)

                if len(numeros) >= 3:
                    self.dados["status"] = status_encontrado
                    self.dados["mensagens"] = numeros[0]
                    self.dados["respostas"] = numeros[1]
                    self.dados["cobradas"] = numeros[2]

                    valor = re.search(
                        r"R\$\s*[\d\.\,]+",
                        linha_limpa,
                        re.IGNORECASE
                    )

                    if valor:
                        self.dados["custo_total"] = valor.group(0)

                    encontrou_linha_resumo = True
                    break

        if not encontrou_linha_resumo:
            padrao_linha = re.search(
                r"(Completa|Enviando|Finalizada).*?([\d\.\,]+)\s+([\d\.\,]+)\s+([\d\.\,]+)\s+(R\$\s*[\d\.\,]+)",
                texto_limpo,
                re.IGNORECASE
            )

            if padrao_linha:
                self.dados["status"] = padrao_linha.group(1)
                self.dados["mensagens"] = padrao_linha.group(2)
                self.dados["respostas"] = padrao_linha.group(3)
                self.dados["cobradas"] = padrao_linha.group(4)
                self.dados["custo_total"] = padrao_linha.group(5)
                encontrou_linha_resumo = True

        if not self.dados["custo_total"]:
            busca_total = re.search(r"R\$\s*[\d\.\,]+", texto_limpo)

            if busca_total:
                self.dados["custo_total"] = busca_total.group(0)

        resposta = self.dados["status_detalhado"].get("Resposta", "")

        if not self.dados["respostas"] and resposta:
            self.dados["respostas"] = resposta

        enviada = self.para_inteiro(self.dados["status_detalhado"].get("Enviada", ""))
        entregue = self.para_inteiro(self.dados["status_detalhado"].get("Entregue", ""))
        falhada = self.para_inteiro(self.dados["status_detalhado"].get("Falhada", ""))
        nao_entregavel = self.para_inteiro(self.dados["status_detalhado"].get("Não Entregável", ""))

        total_mensagens_status = enviada + entregue + falhada + nao_entregavel

        if not self.dados["mensagens"] and total_mensagens_status > 0:
            self.dados["mensagens"] = str(total_mensagens_status)

    def preencher_campos(self):
        for chave, entry in self.campos_gerais.items():
            entry.delete(0, tk.END)
            entry.insert(0, str(self.dados.get(chave, "")))

        for chave, entry in self.campos_status.items():
            entry.delete(0, tk.END)
            entry.insert(0, str(self.dados["status_detalhado"].get(chave, "")))

    def atualizar_dados_pelos_campos(self):
        self.dados["campanha"] = self.entry_campanha.get().strip()
        self.dados["tipo_envio"] = self.entry_tipo_envio.get().strip()
        self.dados["abordagem"] = self.entry_abordagem.get().strip() or "Única"

        for chave, entry in self.campos_gerais.items():
            self.dados[chave] = entry.get().strip()

        for chave, entry in self.campos_status.items():
            self.dados["status_detalhado"][chave] = entry.get().strip()

        self.atualizar_tabelas()

    def atualizar_tabelas(self):
        for item in self.tabela_dados.get_children():
            self.tabela_dados.delete(item)

        self.tabela_dados.insert(
            "",
            "end",
            values=(
                self.dados["campanha"],
                self.dados["abordagem"],
                self.dados["inicio"],
                self.dados["termino"],
                self.dados["status"],
                self.dados["mensagens"],
                self.dados["respostas"],
                self.dados["cobradas"],
                self.dados["custo_total"],
                self.dados["tipo_envio"],
                self.dados["observacao"]
            )
        )

        for item in self.tabela_status.get_children():
            self.tabela_status.delete(item)

        st = self.dados["status_detalhado"]

        self.tabela_status.insert(
            "",
            "end",
            values=(
                self.dados["campanha"],
                self.dados["abordagem"],
                st.get("Enviada", ""),
                st.get("Entregue", ""),
                st.get("Falhada", ""),
                st.get("Não Entregável", ""),
                st.get("Rejeitada", ""),
                st.get("Sem Saldo", ""),
                st.get("Resposta", "")
            )
        )

    def para_inteiro(self, valor):
        texto = str(valor or "").strip()

        if not texto:
            return 0

        texto = texto.replace(".", "")
        texto = texto.replace(",", "")
        texto = re.sub(r"\D", "", texto)

        if not texto:
            return 0

        return int(texto)

    def para_moeda(self, valor):
        texto = str(valor or "").strip()

        if not texto:
            return 0

        texto = texto.replace("R$", "").replace(" ", "")

        if "," in texto:
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", ".")

        try:
            return float(texto)
        except:
            return 0

    def gerar_excel(self):
        self.atualizar_dados_pelos_campos()

        if not self.dados["campanha"]:
            messagebox.showwarning("Atenção", "Preencha o Nome da Campanha.")
            return

        if not self.dados["tipo_envio"]:
            messagebox.showwarning("Atenção", "Preencha o Tipo de Disparo.")
            return

        caminho = filedialog.asksaveasfilename(
            title="Salvar relatório em Excel",
            defaultextension=".xlsx",
            filetypes=[("Arquivo Excel", "*.xlsx")]
        )

        if not caminho:
            return

        try:
            wb = Workbook()
            self.montar_excel(wb)
            wb.save(caminho)

            messagebox.showinfo(
                "Sucesso",
                f"Relatório gerado com sucesso:\n\n{caminho}"
            )

        except Exception as e:
            messagebox.showerror(
                "Erro ao gerar Excel",
                f"Não foi possível gerar o Excel.\n\nErro: {e}"
            )

    def montar_excel(self, wb):
        ws_padrao = wb.active
        wb.remove(ws_padrao)

        ws_dash = wb.create_sheet("Dashboard")
        ws_dados = wb.create_sheet("Dados")
        ws_status = wb.create_sheet("Status_Detalhado")

        azul_escuro = "1F4E78"
        cinza = "D9EAF7"
        cinza_claro = "F2F2F2"
        verde_titulo = "E2F0D9"
        branco = "FFFFFF"
        preto = "000000"

        borda_fina = Side(style="thin", color="000000")
        borda = Border(
            left=borda_fina,
            right=borda_fina,
            top=borda_fina,
            bottom=borda_fina
        )

        def estilo_titulo(celula):
            celula.font = Font(bold=True, size=14, color=branco)
            celula.fill = PatternFill("solid", fgColor=azul_escuro)
            celula.alignment = Alignment(horizontal="center", vertical="center")

        def estilo_secao(celula):
            celula.font = Font(bold=True, size=12, color=preto)
            celula.fill = PatternFill("solid", fgColor=cinza)
            celula.alignment = Alignment(horizontal="left", vertical="center")

        def estilo_cabecalho(celula):
            celula.font = Font(bold=True, color=preto)
            celula.fill = PatternFill("solid", fgColor=cinza_claro)
            celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            celula.border = borda

        def estilo_celula(celula):
            celula.border = borda
            celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        campanha = self.dados["campanha"]
        abordagem = self.dados["abordagem"]
        tipo_envio = self.dados["tipo_envio"]
        inicio = self.dados["inicio"]
        termino = self.dados["termino"]
        status = self.dados["status"]
        mensagens = self.para_inteiro(self.dados["mensagens"])
        respostas = self.para_inteiro(self.dados["respostas"])
        cobradas = self.para_inteiro(self.dados["cobradas"])
        custo_total = self.para_moeda(self.dados["custo_total"])
        observacao = self.dados["observacao"]

        st = self.dados["status_detalhado"]

        enviada = self.para_inteiro(st.get("Enviada", ""))
        entregue = self.para_inteiro(st.get("Entregue", ""))
        falhada = self.para_inteiro(st.get("Falhada", ""))
        nao_entregavel = self.para_inteiro(st.get("Não Entregável", ""))
        rejeitada = self.para_inteiro(st.get("Rejeitada", ""))
        sem_saldo = self.para_inteiro(st.get("Sem Saldo", ""))
        resposta_status = self.para_inteiro(st.get("Resposta", ""))

        if respostas == 0 and resposta_status > 0:
            respostas = resposta_status

        headers_dados = [
            "Campanha",
            "Abordagem",
            "Início",
            "Término",
            "Status",
            "Mensagens",
            "Respostas",
            "Cobradas",
            "Custo Total",
            "Tipo de Envio",
            "Observação"
        ]

        ws_dados.append(headers_dados)

        ws_dados.append([
            campanha,
            abordagem,
            inicio,
            termino,
            status,
            mensagens,
            respostas,
            cobradas,
            custo_total,
            tipo_envio,
            observacao
        ])

        for cell in ws_dados[1]:
            estilo_cabecalho(cell)

        for row in ws_dados.iter_rows(min_row=2, max_row=2, min_col=1, max_col=11):
            for cell in row:
                estilo_celula(cell)

        ws_dados["I2"].number_format = 'R$ #,##0.00'

        larguras_dados = {
            "A": 24,
            "B": 18,
            "C": 22,
            "D": 22,
            "E": 16,
            "F": 14,
            "G": 14,
            "H": 14,
            "I": 16,
            "J": 16,
            "K": 42
        }

        for col, largura in larguras_dados.items():
            ws_dados.column_dimensions[col].width = largura

        ws_dados.freeze_panes = "A2"

        headers_status = [
            "Campanha",
            "Abordagem",
            "Enviada",
            "Entregue",
            "Falhada",
            "Não Entregável",
            "Rejeitada",
            "Sem Saldo",
            "Resposta"
        ]

        ws_status.append(headers_status)

        ws_status.append([
            campanha,
            abordagem,
            enviada,
            entregue,
            falhada,
            nao_entregavel,
            rejeitada,
            sem_saldo,
            resposta_status
        ])

        for cell in ws_status[1]:
            estilo_cabecalho(cell)

        for row in ws_status.iter_rows(min_row=2, max_row=2, min_col=1, max_col=9):
            for cell in row:
                estilo_celula(cell)

        larguras_status = {
            "A": 24,
            "B": 18,
            "C": 14,
            "D": 14,
            "E": 14,
            "F": 18,
            "G": 14,
            "H": 14,
            "I": 14
        }

        for col, largura in larguras_status.items():
            ws_status.column_dimensions[col].width = largura

        ws_status.freeze_panes = "A2"

        ws_dash.merge_cells("A1:K1")
        ws_dash["A1"] = f"RELATÓRIO DE ENVIOS {tipo_envio.upper()} - CAMPANHAS DE CRÉDITO"
        estilo_titulo(ws_dash["A1"])
        ws_dash.row_dimensions[1].height = 26

        ws_dash["A3"] = "Resumo Geral"
        estilo_secao(ws_dash["A3"])

        headers_resumo = [
            "Total de Campanhas",
            "Total de Disparos Primários",
            "Total de Respostas",
            "Total Cobradas",
            "Custo Total",
            "Taxa Resp. / Disparos",
            "Custo Médio / Cobrada"
        ]

        for col, header in enumerate(headers_resumo, start=1):
            celula = ws_dash.cell(row=4, column=col)
            celula.value = header
            estilo_cabecalho(celula)

        ws_dash["A5"] = 1
        ws_dash["B5"] = "=SUM(Dados!F:F)"
        ws_dash["C5"] = "=SUM(Dados!G:G)"
        ws_dash["D5"] = "=SUM(Dados!H:H)"
        ws_dash["E5"] = "=SUM(Dados!I:I)"
        ws_dash["F5"] = "=IFERROR(C5/B5,0)"
        ws_dash["G5"] = "=IFERROR(E5/D5,0)"

        for col in range(1, 8):
            estilo_celula(ws_dash.cell(row=5, column=col))

        ws_dash["E5"].number_format = 'R$ #,##0.00'
        ws_dash["F5"].number_format = '0.00%'
        ws_dash["G5"].number_format = 'R$ #,##0.00'

        ws_dash["A8"] = "Consolidado por Campanha"
        estilo_secao(ws_dash["A8"])

        headers_consolidado = [
            "Campanha",
            "Tipo de Envio",
            "Total Disparos",
            "Total Respostas",
            "Custo Total",
            "Taxa Resposta",
            "Observação"
        ]

        for col, header in enumerate(headers_consolidado, start=1):
            celula = ws_dash.cell(row=9, column=col)
            celula.value = header
            estilo_cabecalho(celula)

        ws_dash["A10"] = campanha
        ws_dash["B10"] = tipo_envio
        ws_dash["C10"] = '=SUMIF(Dados!A:A,A10,Dados!F:F)'
        ws_dash["D10"] = '=SUMIF(Dados!A:A,A10,Dados!G:G)'
        ws_dash["E10"] = '=SUMIF(Dados!A:A,A10,Dados!I:I)'
        ws_dash["F10"] = '=IFERROR(D10/C10,0)'
        ws_dash["G10"] = observacao

        for col in range(1, 8):
            estilo_celula(ws_dash.cell(row=10, column=col))

        ws_dash["E10"].number_format = 'R$ #,##0.00'
        ws_dash["F10"].number_format = '0.00%'

        ws_dash["A12"] = "*Relatório gerado a partir do print da plataforma."
        ws_dash["A12"].font = Font(italic=True)

        ws_dash["A15"] = "Detalhamento dos Envios"
        estilo_secao(ws_dash["A15"])

        headers_detalhe = [
            "Campanha",
            "Abordagem",
            "Início",
            "Término",
            "Status",
            "Mensagens",
            "Respostas",
            "Custo Total",
            "Tipo de Envio",
            "Observação"
        ]

        for col, header in enumerate(headers_detalhe, start=1):
            celula = ws_dash.cell(row=16, column=col)
            celula.value = header
            estilo_cabecalho(celula)

        dados_detalhe = [
            campanha,
            abordagem,
            inicio,
            termino,
            status,
            mensagens,
            respostas,
            custo_total,
            tipo_envio,
            observacao
        ]

        for col, valor in enumerate(dados_detalhe, start=1):
            celula = ws_dash.cell(row=17, column=col)
            celula.value = valor
            estilo_celula(celula)

        ws_dash["H17"].number_format = 'R$ #,##0.00'

        linha_estatistica = 20

        ws_dash.merge_cells(
            start_row=linha_estatistica,
            start_column=1,
            end_row=linha_estatistica,
            end_column=2
        )

        titulo_estatistica = ws_dash.cell(row=linha_estatistica, column=1)
        titulo_estatistica.value = f"Dados Estatísticos de Envio {campanha}"
        titulo_estatistica.font = Font(bold=True, size=12, color="000000")
        titulo_estatistica.fill = PatternFill("solid", fgColor=verde_titulo)
        titulo_estatistica.alignment = Alignment(horizontal="center", vertical="center")
        titulo_estatistica.border = borda

        ws_dash.cell(row=linha_estatistica + 1, column=1).value = "Status"
        ws_dash.cell(row=linha_estatistica + 1, column=2).value = "Quantidade"

        for col in range(1, 3):
            celula = ws_dash.cell(row=linha_estatistica + 1, column=col)
            celula.font = Font(bold=True, color="FFFFFF")
            celula.fill = PatternFill("solid", fgColor=azul_escuro)
            celula.alignment = Alignment(horizontal="center", vertical="center")
            celula.border = borda

        linhas_status_dashboard = [
            ("Enviada", enviada),
            ("Entregue", entregue),
            ("Falhada", falhada),
            ("Não Entregável", nao_entregavel),
            ("Rejeitada", rejeitada)
        ]

        if sem_saldo > 0:
            linhas_status_dashboard.append(("Sem Saldo", sem_saldo))

        linhas_status_dashboard.append(("Resposta", resposta_status))

        linha_atual = linha_estatistica + 2

        for nome_status, quantidade in linhas_status_dashboard:
            ws_dash.cell(row=linha_atual, column=1).value = nome_status
            ws_dash.cell(row=linha_atual, column=2).value = quantidade

            cel_status = ws_dash.cell(row=linha_atual, column=1)
            cel_qtd = ws_dash.cell(row=linha_atual, column=2)

            cel_status.alignment = Alignment(horizontal="left", vertical="center")
            cel_qtd.alignment = Alignment(horizontal="right", vertical="center")

            cel_status.border = borda
            cel_qtd.border = borda

            cel_qtd.number_format = '#,##0'

            linha_atual += 1

        larguras_dash = {
            "A": 28,
            "B": 18,
            "C": 24,
            "D": 24,
            "E": 16,
            "F": 20,
            "G": 18,
            "H": 18,
            "I": 18,
            "J": 42,
            "K": 12
        }

        for col, largura in larguras_dash.items():
            ws_dash.column_dimensions[col].width = largura

        for row in range(1, 45):
            ws_dash.row_dimensions[row].height = 22

        ws_dash.freeze_panes = "A16"

        for ws in [ws_dash, ws_dados, ws_status]:
            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(
                        horizontal=cell.alignment.horizontal or "center",
                        vertical="center",
                        wrap_text=True
                    )


if __name__ == "__main__":
    root = tk.Tk()
    app = GeradorRelatorioSMS(root)
    root.mainloop()
