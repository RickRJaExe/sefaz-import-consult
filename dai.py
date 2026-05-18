from datetime import datetime
import base64
import customtkinter as ctk
from tkinter import ttk, messagebox
import win32com.client
import subprocess
import re
import json
import pandas as pd

VALIDADE = "MjAyNi0xMi0zMQ=="

def verificar_validade():

    data_limite = base64.b64decode(
        VALIDADE
    ).decode()

    hoje = datetime.now().date()

    validade = datetime.strptime(
        data_limite,
        "%Y-%m-%d"
    ).date()

    if hoje > validade:

        messagebox.showerror(
            "Licença Expirada",
            (
                "A validade do sistema expirou.\n\n"
                "Entre em contato com o administrador."
            )
        )

        exit()

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("green")


class App(ctk.CTk):

    def __init__(self):

        super().__init__()

        self.title("Consulta DAI / DI / DUIMP - SEFAZ/AM")

        self.geometry("1800x950")

        self.dados_excel = []

        # =====================================================
        # CERTIFICADOS
        # =====================================================

        self.certificados = self.carregar_certificados()

        # =====================================================
        # GRID
        # =====================================================

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # =====================================================
        # MENU ESQUERDO
        # =====================================================

        self.left_frame = ctk.CTkFrame(
            self,
            width=320
        )

        self.left_frame.grid(
            row=0,
            column=0,
            sticky="ns"
        )

        # =====================================================
        # TÍTULO
        # =====================================================

        titulo = ctk.CTkLabel(
            self.left_frame,
            text="Consulta DAI",
            font=("Arial", 32, "bold")
        )

        titulo.pack(
            pady=(30, 20)
        )

        # =====================================================
        # NÚMERO
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Número Documento",
            font=("Arial", 18, "bold")
        ).pack(pady=(10, 5))

        self.numero_entry = ctk.CTkEntry(
            self.left_frame,
            width=280,
            height=40,
            font=("Arial", 16)
        )

        self.numero_entry.pack()

        # =====================================================
        # TIPO
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Tipo Documento",
            font=("Arial", 18, "bold")
        ).pack(pady=(25, 5))

        self.tipo_combo = ctk.CTkComboBox(
            self.left_frame,
            values=["AUTO", "DAI", "DI", "DUIMP"],
            width=220,
            height=40
        )

        self.tipo_combo.set("AUTO")

        self.tipo_combo.pack()

        # =====================================================
        # CERTIFICADO
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Certificado Instalado",
            font=("Arial", 18, "bold")
        ).pack(pady=(25, 5))

        nomes = list(
            self.certificados.keys()
        )

        if not nomes:

            nomes = [
                "Nenhum certificado encontrado"
            ]

        self.cert_combo = ctk.CTkComboBox(
            self.left_frame,
            values=nomes,
            width=280,
            height=40
        )

        self.cert_combo.pack()

        # =====================================================
        # CONSULTAR
        # =====================================================

        self.btn_consultar = ctk.CTkButton(
            self.left_frame,
            text="CONSULTAR",
            height=55,
            font=("Arial", 22, "bold"),
            command=self.consultar
        )

        self.btn_consultar.pack(
            pady=(30, 10),
            padx=20,
            fill="x"
        )

        # =====================================================
        # CONSULTA MASSA
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Consulta em Massa",
            font=("Arial", 20, "bold")
        ).pack(pady=(25, 5))

        self.massa_text = ctk.CTkTextbox(
            self.left_frame,
            width=280,
            height=180,
            font=("Consolas", 14)
        )

        self.massa_text.pack()

        # =====================================================
        # BOTÃO MASSA
        # =====================================================

        self.btn_massa = ctk.CTkButton(
            self.left_frame,
            text="CONSULTAR EM MASSA",
            height=50,
            command=self.consultar_massa
        )

        self.btn_massa.pack(
            pady=15,
            padx=20,
            fill="x"
        )

        # =====================================================
        # EXPORTAR
        # =====================================================

        self.btn_excel = ctk.CTkButton(
            self.left_frame,
            text="EXPORTAR EXCEL",
            height=45,
            command=self.exportar_excel
        )

        self.btn_excel.pack(
            pady=(0, 20),
            padx=20,
            fill="x"
        )

        # =====================================================
        # FRAME DIREITA
        # =====================================================

        self.right_frame = ctk.CTkFrame(self)

        self.right_frame.grid(
            row=0,
            column=1,
            sticky="nsew",
            padx=10,
            pady=10
        )

        self.right_frame.grid_columnconfigure(
            (0, 1, 2),
            weight=1
        )

        # =====================================================
        # CARDS
        # =====================================================

        self.campos = {}

        campos = [

            "Canal",
            "Fornecedor",
            "Destinatário",

            "Emissão",
            "Desembaraço",
            "Selagem",

            "Número Selo",
            "Câmbio",
            "Etapa"
        ]

        linha = 0
        coluna = 0

        for campo in campos:

            frame = ctk.CTkFrame(
                self.right_frame,
                height=120
            )

            frame.grid(
                row=linha,
                column=coluna,
                padx=10,
                pady=10,
                sticky="nsew"
            )

            titulo = ctk.CTkLabel(
                frame,
                text=campo,
                font=("Arial", 18, "bold")
            )

            titulo.pack(
                pady=(20, 10)
            )

            valor = ctk.CTkLabel(
                frame,
                text="-",
                font=("Arial", 16),
                wraplength=250
            )

            valor.pack(pady=10)

            self.campos[campo] = valor

            coluna += 1

            if coluna > 2:

                coluna = 0
                linha += 1

        # =====================================================
        # TREEVIEW
        # =====================================================

        self.tree = ttk.Treeview(
            self.right_frame,
            columns=(

                "DAI",
                "Canal",
                "Fornecedor",
                "Destinatário",

                "Emissão",
                "Desembaraço",
                "Selagem",

                "Número Selo",
                "Câmbio",
                "Etapa",

                "Carga Liberada",
                "Liberação Ciência"

            ),
            show="headings",
            height=12
        )

        # =====================================================
        # HEADERS
        # =====================================================

        self.tree.heading("DAI", text="DAI")
        self.tree.heading("Canal", text="Canal")
        self.tree.heading("Fornecedor", text="Fornecedor")
        self.tree.heading("Destinatário", text="Destinatário")

        self.tree.heading("Emissão", text="Emissão")
        self.tree.heading("Desembaraço", text="Desembaraço")
        self.tree.heading("Selagem", text="Selagem")

        self.tree.heading("Número Selo", text="Número Selo")
        self.tree.heading("Câmbio", text="Câmbio")
        self.tree.heading("Etapa", text="Etapa")

        self.tree.heading(
            "Carga Liberada",
            text="Carga Liberada"
        )

        self.tree.heading(
            "Liberação Ciência",
            text="Liberação Ciência"
        )

        # =====================================================
        # COLUNAS
        # =====================================================

        self.tree.column(
            "DAI",
            width=140,
            anchor="center"
        )

        self.tree.column(
            "Canal",
            width=90,
            anchor="center"
        )

        self.tree.column(
            "Fornecedor",
            width=320
        )

        self.tree.column(
            "Destinatário",
            width=320
        )

        self.tree.column(
            "Emissão",
            width=120,
            anchor="center"
        )

        self.tree.column(
            "Desembaraço",
            width=120,
            anchor="center"
        )

        self.tree.column(
            "Selagem",
            width=120,
            anchor="center"
        )

        self.tree.column(
            "Número Selo",
            width=120,
            anchor="center"
        )

        self.tree.column(
            "Câmbio",
            width=100,
            anchor="center"
        )

        self.tree.column(
            "Etapa",
            width=420
        )

        self.tree.column(
            "Carga Liberada",
            width=140,
            anchor="center"
        )

        self.tree.column(
            "Liberação Ciência",
            width=200,
            anchor="center"
        )

        # =====================================================
        # GRID TREE
        # =====================================================

        self.tree.grid(
            row=5,
            column=0,
            columnspan=3,
            sticky="nsew",
            padx=10,
            pady=20
        )

        self.tree.bind(
            "<<TreeviewSelect>>",
            self.selecionar_linha
        )

        # =====================================================
        # SCROLLBAR
        # =====================================================

        scroll_y = ttk.Scrollbar(
            self.right_frame,
            orient="vertical",
            command=self.tree.yview
        )

        scroll_y.grid(
            row=5,
            column=3,
            sticky="ns"
        )

        self.tree.configure(
            yscrollcommand=scroll_y.set
        )

    # =====================================================
    # CERTIFICADOS
    # =====================================================

    def carregar_certificados(self):

        resultado = subprocess.check_output(
            "certutil -user -store my",
            text=True,
            encoding="utf-8",
            errors="ignore"
        )

        blocos = resultado.split(
            "================ Certificado"
        )

        certificados = {}

        for bloco in blocos:

            if "ICP-Brasil" not in bloco:
                continue

            try:

                requerente = re.search(
                    r"Requerente:\s(.+)",
                    bloco
                )

                if not requerente:
                    continue

                requerente = requerente.group(1)

                cn = re.search(
                    r"CN=([^:,]+)",
                    requerente
                )

                if not cn:
                    continue

                nome = cn.group(1).strip()

                if len(nome) > 30 and "-" in nome:
                    continue

                if nome.lower().startswith("trust_"):
                    continue

                certificados[nome] = nome
                

            except:
                pass

        return certificados

    # =====================================================
    # CONSULTA API
    # =====================================================

    def consultar_api(self, dai):

        cert_nome = self.cert_combo.get()

        url = (
            "https://sistemas.sefaz.am.gov.br/"
            "dfe-api/gddi/v1/documento-importacao/"
            f"selagem?nrDaiFormatado={dai}"
        )

        http = win32com.client.Dispatch(
            "WinHttp.WinHttpRequest.5.1"
        )

        http.Open(
            "POST",
            url,
            False
        )

        http.SetClientCertificate(
            f"CURRENT_USER\\MY\\{cert_nome}"
        )

        http.SetRequestHeader(
            "Accept",
            "application/json"
        )

        http.Send()

        status = http.Status

        resposta = http.ResponseText

        if status != 200:

            raise Exception(
                f"HTTP {status}\n\n{resposta}"
            )

        return json.loads(resposta)

    # =====================================================
    # CONSULTAR
    # =====================================================

    def consultar(self):

        try:

            dai = self.numero_entry.get().strip()

            dados = self.consultar_api(dai)

            self.campos["Canal"].configure(
                text=dados.get(
                    "situacaoCanal",
                    "-"
                )
            )

            self.campos["Fornecedor"].configure(
                text=dados.get(
                    "nmFornecedor",
                    "-"
                )
            )

            self.campos["Destinatário"].configure(
                text=dados.get(
                    "nmDestinatario",
                    "-"
                )
            )

            self.campos["Emissão"].configure(
                text=dados.get(
                    "dtEmissao",
                    "-"
                )
            )

            self.campos["Desembaraço"].configure(
                text=dados.get(
                    "dtDesembaraco",
                    "-"
                )
            )

            self.campos["Selagem"].configure(
                text=dados.get(
                    "dtSelagem",
                    "-"
                )
            )

            self.campos["Número Selo"].configure(
                text=dados.get(
                    "nrSelo",
                    "-"
                )
            )

            self.campos["Câmbio"].configure(
                text=dados.get(
                    "vlCambio",
                    "-"
                )
            )

            self.campos["Etapa"].configure(
                text=dados.get(
                    "etapaParametrizacao",
                    "-"
                )
            )

        except Exception as e:

            messagebox.showerror(
                "Erro",
                str(e)
            )

    # =====================================================
    # CONSULTA MASSA
    # =====================================================

    def consultar_massa(self):

        self.tree.delete(
            *self.tree.get_children()
        )

        self.dados_excel = []

        linhas = self.massa_text.get(
            "1.0",
            "end"
        ).splitlines()

        linhas = [
            l.strip()
            for l in linhas
            if l.strip()
        ]

        for dai in linhas:

            try:

                dados = self.consultar_api(dai)

                self.tree.insert(
                    "",
                    "end",
                    values=(

                        dai,

                        dados.get(
                            "situacaoCanal",
                            "-"
                        ),

                        dados.get(
                            "nmFornecedor",
                            "-"
                        ),

                        dados.get(
                            "nmDestinatario",
                            "-"
                        ),

                        dados.get(
                            "dtEmissao",
                            "-"
                        ),

                        dados.get(
                            "dtDesembaraco",
                            "-"
                        ),

                        dados.get(
                            "dtSelagem",
                            "-"
                        ),

                        dados.get(
                            "nrSelo",
                            "-"
                        ),

                        dados.get(
                            "vlCambio",
                            "-"
                        ),

                        dados.get(
                            "etapaParametrizacao",
                            "-"
                        ),

                        dados.get(
                            "csCargaLiberadaParaRetirada",
                            "-"
                        ),

                        dados.get(
                            "previsaoLiberacaoCienciaCanalVistoriaF",
                            "-"
                        )
                    )
                )

                self.dados_excel.append({

                    "DAI": dai,

                    "Canal": dados.get(
                        "situacaoCanal",
                        "-"
                    ),

                    "Fornecedor": dados.get(
                        "nmFornecedor",
                        "-"
                    ),

                    "Destinatário": dados.get(
                        "nmDestinatario",
                        "-"
                    ),

                    "Emissão": dados.get(
                        "dtEmissao",
                        "-"
                    ),

                    "Desembaraço": dados.get(
                        "dtDesembaraco",
                        "-"
                    ),

                    "Selagem": dados.get(
                        "dtSelagem",
                        "-"
                    ),

                    "Número Selo": dados.get(
                        "nrSelo",
                        "-"
                    ),

                    "Câmbio": dados.get(
                        "vlCambio",
                        "-"
                    ),

                    "Etapa": dados.get(
                        "etapaParametrizacao",
                        "-"
                    ),

                    "Carga Liberada": dados.get(
                        "csCargaLiberadaParaRetirada",
                        "-"
                    ),

                    "Liberação Ciência": dados.get(
                        "previsaoLiberacaoCienciaCanalVistoriaF",
                        "-"
                    )
                })

            except Exception as e:

                self.tree.insert(
                    "",
                    "end",
                    values=(
                        dai,
                        "ERRO",
                        str(e),
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                        ""
                    )
                )

        # =====================================================
    # SELECIONAR LINHA
    # =====================================================

    def selecionar_linha(self, event):

        try:

            item = self.tree.selection()[0]

            valores = self.tree.item(
                item,
                "values"
            )

            self.campos["Canal"].configure(
                text=valores[1]
            )

            self.campos["Fornecedor"].configure(
                text=valores[2]
            )

            self.campos["Destinatário"].configure(
                text=valores[3]
            )

            self.campos["Emissão"].configure(
                text=valores[4]
            )

            self.campos["Desembaraço"].configure(
                text=valores[5]
            )

            self.campos["Selagem"].configure(
                text=valores[6]
            )

            self.campos["Número Selo"].configure(
                text=valores[7]
            )

            self.campos["Câmbio"].configure(
                text=valores[8]
            )

            self.campos["Etapa"].configure(
                text=valores[9]
            )

        except:
            pass

    # =====================================================
    # EXPORTAR
    # =====================================================

    def exportar_excel(self):

        if not self.dados_excel:

            messagebox.showwarning(
                "Aviso",
                "Nenhum dado para exportar"
            )

            return

        try:

            from datetime import datetime

            df = pd.DataFrame(
                self.dados_excel
            )

            data_hora = datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )

            arquivo = (
                f"relatorio_dai_{data_hora}.xlsx"
            )

            df.to_excel(
                arquivo,
                index=False
            )

            messagebox.showinfo(
                "Excel",
                (
                    "Relatório exportado com sucesso!\n\n"
                    f"Arquivo:\n{arquivo}"
                )
            )

        except Exception as e:

            messagebox.showerror(
                "Erro Excel",
                str(e)
            )

# =====================================================
# MAIN
# =====================================================

if __name__ == "__main__":

    verificar_validade()

    app = App()

    app.mainloop()