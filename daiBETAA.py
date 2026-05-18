import customtkinter as ctk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
import json

from requests_pkcs12 import post as pkcs12_post

# =========================================================
# CONFIG
# =========================================================

URL = "https://sistemas.sefaz.am.gov.br/dfe-api/gddi/v1/documento-importacao/selagem"

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("green")


# =========================================================
# APP
# =========================================================

class App(ctk.CTk):

    def __init__(self):

        super().__init__()

        self.title("Consulta DAI / DI / DUIMP - SEFAZ/AM")

        self.geometry("1700x950")

        self.resultados_massa = []

        # =====================================================
        # MAIN
        # =====================================================

        self.main_frame = ctk.CTkFrame(self)

        self.main_frame.pack(
            fill="both",
            expand=True,
            padx=10,
            pady=10
        )

        # =====================================================
        # LEFT
        # =====================================================

        self.left_frame = ctk.CTkFrame(
            self.main_frame,
            width=350
        )

        self.left_frame.pack(
            side="left",
            fill="y",
            padx=(0, 10)
        )

        # =====================================================
        # RIGHT
        # =====================================================

        self.right_frame = ctk.CTkFrame(
            self.main_frame
        )

        self.right_frame.pack(
            side="right",
            fill="both",
            expand=True
        )

        # =====================================================
        # TÍTULO
        # =====================================================

        titulo = ctk.CTkLabel(
            self.left_frame,
            text="Consulta DAI",
            font=("Arial", 30, "bold")
        )

        titulo.pack(pady=20)

        # =====================================================
        # DOCUMENTO
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Número Documento",
            font=("Arial", 16, "bold")
        ).pack(pady=(10, 5))

        self.numero_entry = ctk.CTkEntry(
            self.left_frame,
            width=320,
            height=40,
            placeholder_text="25/2715899-3"
        )

        self.numero_entry.pack()

        # =====================================================
        # TIPO
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Tipo Documento",
            font=("Arial", 16, "bold")
        ).pack(pady=(20, 5))

        self.tipo_combo = ctk.CTkComboBox(
            self.left_frame,
            values=["AUTO", "DAI", "DI", "DUIMP"],
            width=250,
            height=35
        )

        self.tipo_combo.set("AUTO")

        self.tipo_combo.pack()

        # =====================================================
        # CERTIFICADO
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Certificado Digital",
            font=("Arial", 16, "bold")
        ).pack(pady=(20, 5))

        self.cert_entry = ctk.CTkEntry(
            self.left_frame,
            width=320,
            height=40
        )

        self.cert_entry.pack()

        ctk.CTkButton(
            self.left_frame,
            text="Selecionar Certificado",
            command=self.selecionar_certificado,
            height=40
        ).pack(pady=10)

        # =====================================================
        # SENHA
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Senha Certificado",
            font=("Arial", 16, "bold")
        ).pack(pady=(20, 5))

        self.senha_entry = ctk.CTkEntry(
            self.left_frame,
            show="*",
            width=320,
            height=40
        )

        self.senha_entry.pack()

        # =====================================================
        # CONSULTAR
        # =====================================================

        ctk.CTkButton(
            self.left_frame,
            text="CONSULTAR",
            command=self.consultar,
            height=50,
            font=("Arial", 18, "bold")
        ).pack(
            pady=20,
            padx=20,
            fill="x"
        )

        # =====================================================
        # CONSULTA MASSA
        # =====================================================

        ctk.CTkLabel(
            self.left_frame,
            text="Consulta em Massa",
            font=("Arial", 18, "bold")
        ).pack(pady=(20, 5))

        self.lista_dais = ctk.CTkTextbox(
            self.left_frame,
            width=320,
            height=180
        )

        self.lista_dais.pack(pady=10)

        ctk.CTkButton(
            self.left_frame,
            text="CONSULTAR EM MASSA",
            command=self.consulta_massa,
            height=45,
            font=("Arial", 16, "bold")
        ).pack(
            pady=10,
            padx=20,
            fill="x"
        )

        # =====================================================
        # EXPORTAR
        # =====================================================

        ctk.CTkButton(
            self.left_frame,
            text="EXPORTAR EXCEL",
            command=self.exportar_excel,
            height=45
        ).pack(
            pady=10,
            padx=20,
            fill="x"
        )

        # =====================================================
        # RESULTADO CARDS
        # =====================================================

        self.resultado_frame = ctk.CTkScrollableFrame(
            self.right_frame,
            height=500
        )

        self.resultado_frame.pack(
            fill="both",
            expand=True,
            padx=10,
            pady=10
        )

        # =====================================================
        # TABELA
        # =====================================================

        self.tree = ttk.Treeview(
            self.right_frame,
            columns=(
                "DAI",
                "Canal",
                "Fornecedor",
                "Destinatário",
                "Selo",
                "Câmbio",
                "Emissão",
                "Desembaraço"
            ),
            show="headings",
            height=10
        )

        self.tree.heading("DAI", text="DAI")
        self.tree.heading("Canal", text="Canal")
        self.tree.heading("Fornecedor", text="Fornecedor")
        self.tree.heading("Destinatário", text="Destinatário")
        self.tree.heading("Selo", text="Selo")
        self.tree.heading("Câmbio", text="Câmbio")
        self.tree.heading("Emissão", text="Emissão")
        self.tree.heading("Desembaraço", text="Desembaraço")

        self.tree.column("DAI", width=140)
        self.tree.column("Canal", width=90)
        self.tree.column("Fornecedor", width=350)
        self.tree.column("Destinatário", width=350)
        self.tree.column("Selo", width=100)
        self.tree.column("Câmbio", width=100)
        self.tree.column("Emissão", width=120)
        self.tree.column("Desembaraço", width=120)

        self.tree.pack(
            fill="x",
            padx=10,
            pady=10
        )

    # =====================================================
    # CERTIFICADO
    # =====================================================

    def selecionar_certificado(self):

        caminho = filedialog.askopenfilename(
            title="Selecionar Certificado",
            filetypes=[
                ("Certificados", "*.pfx *.p12")
            ]
        )

        if caminho:

            self.cert_entry.delete(0, "end")

            self.cert_entry.insert(0, caminho)

    # =====================================================
    # LIMPAR
    # =====================================================

    def limpar_resultado(self):

        for widget in self.resultado_frame.winfo_children():

            widget.destroy()

    # =====================================================
    # CARD
    # =====================================================

    def criar_card(
        self,
        titulo,
        valor,
        row,
        column
    ):

        frame = ctk.CTkFrame(
            self.resultado_frame,
            corner_radius=15,
            fg_color="#1f2937"
        )

        frame.grid(
            row=row,
            column=column,
            padx=15,
            pady=15,
            sticky="nsew"
        )

        titulo_label = ctk.CTkLabel(
            frame,
            text=titulo,
            font=("Arial", 16, "bold")
        )

        titulo_label.pack(
            pady=(15, 5),
            padx=15
        )

        valor_label = ctk.CTkLabel(
            frame,
            text=str(valor),
            font=("Arial", 18),
            wraplength=280,
            justify="center"
        )

        valor_label.pack(
            pady=(0, 15),
            padx=15
        )

    # =====================================================
    # CONSULTA INDIVIDUAL
    # =====================================================

    def consultar(self):

        self.limpar_resultado()

        numero = self.numero_entry.get().strip()

        tipo = self.tipo_combo.get()

        cert = self.cert_entry.get().strip()

        senha = self.senha_entry.get()

        if not numero:

            messagebox.showerror(
                "Erro",
                "Informe o documento"
            )

            return

        if not os.path.isfile(cert):

            messagebox.showerror(
                "Erro",
                "Certificado inválido"
            )

            return

        try:

            params = {
                "nrDaiFormatado": numero
            }

            if tipo != "AUTO":

                params["tipoDocumento"] = tipo

            response = pkcs12_post(
                URL,
                params=params,
                pkcs12_filename=cert,
                pkcs12_password=senha,
                headers={
                    "Accept": "application/json"
                },
                timeout=60
            )

            dados = response.json()

            if response.status_code != 200:

                messagebox.showerror(
                    "Erro",
                    json.dumps(
                        dados,
                        indent=2,
                        ensure_ascii=False
                    )
                )

                return

            etapa = dados.get(
                "etapaParametrizacao",
                "-"
            )

            try:

                etapa = etapa.encode(
                    "latin1"
                ).decode(
                    "utf-8"
                )

            except:
                pass

            self.criar_card(
                "Canal",
                dados.get("situacaoCanal", "-"),
                0,
                0
            )

            self.criar_card(
                "Fornecedor",
                dados.get("nmFornecedor", "-"),
                0,
                1
            )

            self.criar_card(
                "Destinatário",
                dados.get("nmDestinatario", "-"),
                0,
                2
            )

            self.criar_card(
                "Emissão",
                dados.get("dtEmissao", "-"),
                1,
                0
            )

            self.criar_card(
                "Desembaraço",
                dados.get("dtDesembaraco", "-"),
                1,
                1
            )

            self.criar_card(
                "Selagem",
                dados.get("dtSelagem", "-"),
                1,
                2
            )

            self.criar_card(
                "Número Selo",
                dados.get("nrSelo", "-"),
                2,
                0
            )

            self.criar_card(
                "Câmbio",
                dados.get("vlCambio", "-"),
                2,
                1
            )

            self.criar_card(
                "Etapa",
                etapa,
                2,
                2
            )

        except Exception as e:

            messagebox.showerror(
                "Erro",
                str(e)
            )

    # =====================================================
    # CONSULTA MASSA
    # =====================================================

    def consulta_massa(self):

        self.tree.delete(
            *self.tree.get_children()
        )

        self.resultados_massa.clear()

        cert = self.cert_entry.get().strip()

        senha = self.senha_entry.get()

        tipo = self.tipo_combo.get()

        dais = self.lista_dais.get(
            "1.0",
            "end"
        ).splitlines()

        for dai in dais:

            dai = dai.strip()

            if not dai:
                continue

            try:

                params = {
                    "nrDaiFormatado": dai
                }

                if tipo != "AUTO":

                    params["tipoDocumento"] = tipo

                response = pkcs12_post(
                    URL,
                    params=params,
                    pkcs12_filename=cert,
                    pkcs12_password=senha,
                    headers={
                        "Accept": "application/json"
                    },
                    timeout=60
                )

                dados = response.json()

                if response.status_code != 200:
                    continue

                item = self.tree.insert(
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
                            "nrSelo",
                            "-"
                        ),

                        dados.get(
                            "vlCambio",
                            "-"
                        ),

                        dados.get(
                            "dtEmissao",
                            "-"
                        ),

                        dados.get(
                            "dtDesembaraco",
                            "-"
                        )
                    )
                )

                canal = dados.get(
                    "situacaoCanal",
                    ""
                ).lower()

                if canal == "verde":

                    self.tree.tag_configure(
                        "verde",
                        background="#14532d",
                        foreground="white"
                    )

                    self.tree.item(
                        item,
                        tags=("verde",)
                    )

                elif canal == "amarelo":

                    self.tree.tag_configure(
                        "amarelo",
                        background="#854d0e",
                        foreground="white"
                    )

                    self.tree.item(
                        item,
                        tags=("amarelo",)
                    )

                elif canal == "vermelho":

                    self.tree.tag_configure(
                        "vermelho",
                        background="#7f1d1d",
                        foreground="white"
                    )

                    self.tree.item(
                        item,
                        tags=("vermelho",)
                    )

                etapa = dados.get(
                    "etapaParametrizacao",
                    "-"
                )

                try:

                    etapa = etapa.encode(
                        "latin1"
                    ).decode(
                        "utf-8"
                    )

                except:
                    pass

                self.resultados_massa.append({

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

                    "Etapa": etapa,

                    "Carga Liberada": (
                        "SIM"
                        if dados.get(
                            "csCargaLiberadaParaRetirada",
                            "N"
                        ) == "S"
                        else "NÃO"
                    ),

                    "Liberação Ciência": dados.get(
                        "previsaoLiberacaoCienciaCanalVistoriaF",
                        "-"
                    )
                })

            except Exception as e:

                print(e)

    # =====================================================
    # EXPORTAR EXCEL
    # =====================================================

    def exportar_excel(self):

        if not self.resultados_massa:

            messagebox.showwarning(
                "Aviso",
                "Nenhum resultado para exportar"
            )

            return

        arquivo = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[
                ("Excel", "*.xlsx")
            ]
        )

        if not arquivo:
            return

        df = pd.DataFrame(
            self.resultados_massa
        )

        with pd.ExcelWriter(
            arquivo,
            engine="openpyxl"
        ) as writer:

            df.to_excel(
                writer,
                index=False,
                sheet_name="DAIs"
            )

            ws = writer.sheets["DAIs"]

            # Ajuste automático
            for coluna in ws.columns:

                maior = 0

                letra = coluna[0].column_letter

                for cell in coluna:

                    try:

                        tamanho = len(
                            str(cell.value)
                        )

                        if tamanho > maior:
                            maior = tamanho

                    except:
                        pass

                ajuste = maior + 5

                ws.column_dimensions[
                    letra
                ].width = ajuste

        messagebox.showinfo(
            "Sucesso",
            "Excel exportado com sucesso"
        )


# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":

    app = App()

    app.mainloop()