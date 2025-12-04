
# src/ui.py
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from docx import Document
import matplotlib.pyplot as plt
from .auditor import AuditorFiscalBancario

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Auditoria Fiscal Bancária — Município de Piên/PR (v3)")
        self.geometry("860x560")
        self.auditor = AuditorFiscalBancario()

        self.extrato_path = tk.StringVar()
        self.receita_path = tk.StringVar()
        self.contrib_path = tk.StringVar()
        self.ibge_code = tk.StringVar()

        self.conc_df = pd.DataFrame()
        self.dups_extrato = pd.DataFrame()
        self.pix_pat = pd.DataFrame()
        self.taxas_comp = pd.DataFrame()
        self.resumo = {}

        # Menu
        menubar = tk.Menu(self)
        filemenu = tk.Menu(menubar, tearoff=0)
        filemenu.add_command(label="Exportar Excel...", command=self.export_excel)
        filemenu.add_command(label="Gerar Relatório DOCX...", command=self.export_docx)
        menubar.add_cascade(label="Arquivo", menu=filemenu)
        self.config(menu=menubar)

        # Layout
        tk.Label(self, text="Código IBGE (7 dígitos):").grid(row=0, column=0, sticky="w", padx=8, pady=8)
        tk.Entry(self, textvariable=self.ibge_code, width=20).grid(row=0, column=1, sticky="w")

        tk.Label(self, text="Extrato bancário (CSV):").grid(row=1, column=0, sticky="w", padx=8)
        tk.Entry(self, textvariable=self.extrato_path, width=60).grid(row=1, column=1, sticky="w")
        tk.Button(self, text="Buscar...", command=self.pick_extrato).grid(row=1, column=2, padx=6)

        tk.Label(self, text="Receita municipal (CSV):").grid(row=2, column=0, sticky="w", padx=8)
        tk.Entry(self, textvariable=self.receita_path, width=60).grid(row=2, column=1, sticky="w")
        tk.Button(self, text="Buscar...", command=self.pick_receita).grid(row=2, column=2, padx=6)

        tk.Label(self, text="Cadastro contribuintes (CSV):").grid(row=3, column=0, sticky="w", padx=8)
        tk.Entry(self, textvariable=self.contrib_path, width=60).grid(row=3, column=1, sticky="w")
        tk.Button(self, text="Buscar...", command=self.pick_contrib).grid(row=3, column=2, padx=6)

        tk.Button(self, text="Rodar Auditoria", command=self.run_auditoria, bg="#1463D2", fg="white").grid(row=4, column=1, pady=16)

        self.output_box = tk.Text(self, height=18, width=110)
        self.output_box.grid(row=5, column=0, columnspan=3, padx=8, pady=8)

    def pick_extrato(self):
        path = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if path:
            self.extrato_path.set(path)

    def pick_receita(self):
        path = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if path:
            self.receita_path.set(path)

    def pick_contrib(self):
        path = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if path:
            self.contrib_path.set(path)

    def run_auditoria(self):
        ibge = self.ibge_code.get().strip()
        if not self.auditor.checa_ibge(ibge):
            messagebox.showerror("IBGE inválido", "Informe um código IBGE de 7 dígitos.")
            return
        if not self.extrato_path.get() or not self.receita_path.get():
            messagebox.showerror("Arquivos faltando", "Selecione ao menos Extrato e Receita.")
            return
        try:
            extrato_df = self.auditor.load_extrato(self.extrato_path.get())
            receita_df = self.auditor.load_receita(self.receita_path.get())

            self.conc_df = self.auditor.conciliar(extrato_df, receita_df)
            nao_conc = self.conc_df[self.conc_df.get('nao_conciliado', False) == True] if 'nao_conciliado' in self.conc_df.columns else pd.DataFrame()

            self.dups_extrato = self.auditor.detecta_duplicidades(extrato_df, ["data", "valor", "documento"])
            self.pix_pat = self.auditor.padroes_pix_transfer(extrato_df)
            self.taxas_comp = self.auditor.taxas_juros_competencia(extrato_df)

            doc_invalidos = 0
            if self.contrib_path.get():
                contrib_df = self.auditor.load_contribuintes(self.contrib_path.get())
                if "documento" in contrib_df.columns:
                    doc_invalidos = contrib_df["documento"].apply(self.auditor.valida_documento).eq(False).sum()

            self.resumo = {
                "IBGE": ibge,
                "Nao_conciliados": int(len(nao_conc)),
                "Duplicidades_extrato": int(len(self.dups_extrato)),
                "PIX_incomuns": int(len(self.pix_pat)),
                "Taxas_ou_fora_competencia": int(len(self.taxas_comp)),
                "Documentos_invalidos": int(doc_invalidos),
            }

            out = [
                f"Registros não conciliados: {self.resumo['Nao_conciliados']}",
                f"Duplicidades no extrato: {self.resumo['Duplicidades_extrato']}",
                f"Padrões PIX/transfer incomuns: {self.resumo['PIX_incomuns']}",
                f"Taxas/Juros ou fora de competência: {self.resumo['Taxas_ou_fora_competencia']}",
                f"Documentos inválidos no cadastro: {self.resumo['Documentos_invalidos']}",
            ]

            self.output_box.delete("1.0", tk.END)
            self.output_box.insert(tk.END, "
".join(out))
            messagebox.showinfo("Concluído", "Auditoria executada com sucesso. Você pode exportar em Arquivo → Exportar Excel/DOCX.")

        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao executar auditoria: {e}")

    def export_excel(self):
        if self.conc_df.empty:
            messagebox.showwarning("Sem dados", "Execute a auditoria antes de exportar.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            self.auditor.exporta_excel(path, self.resumo, self.conc_df, self.dups_extrato, self.pix_pat, self.taxas_comp)
            messagebox.showinfo("Exportado", f"Planilha salva em:
{path}")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao exportar Excel: {e}")

    def export_docx(self):
        if not self.resumo:
            messagebox.showwarning("Sem dados", "Execute a auditoria antes de gerar o relatório.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word", "*.docx")])
        if not path:
            return
        try:
            # Gera gráfico de barras com os indicadores
            labels = [
                'Não conciliados',
                'Duplicidades',
                'PIX incomuns',
                'Taxas/fora competência',
                'Docs inválidos'
            ]
            values = [
                self.resumo.get('Nao_conciliados', 0),
                self.resumo.get('Duplicidades_extrato', 0),
                self.resumo.get('PIX_incomuns', 0),
                self.resumo.get('Taxas_ou_fora_competencia', 0),
                self.resumo.get('Documentos_invalidos', 0)
            ]
            plt.figure(figsize=(8, 4))
            bars = plt.bar(labels, values, color=['#1463D2','#0B84A5','#6F4E7C','#FFA056','#4C9F70'])
            plt.title('Resumo da Auditoria')
            plt.ylabel('Quantidade')
            plt.tight_layout()
            chart_path = path.replace('.docx', '_grafico.png')
            plt.savefig(chart_path, dpi=160)
            plt.close()

            # Monta o DOCX
            doc = Document()
            doc.add_heading('Relatório de Auditoria Fiscal Bancária', level=1)
            doc.add_paragraph(f"Município (IBGE): {self.resumo.get('IBGE')}")
            doc.add_paragraph(f"Registros não conciliados: {self.resumo.get('Nao_conciliados')}")
            doc.add_paragraph(f"Duplicidades no extrato: {self.resumo.get('Duplicidades_extrato')}")
            doc.add_paragraph(f"Padrões PIX/transfer incomuns: {self.resumo.get('PIX_incomuns')}")
            doc.add_paragraph(f"Taxas/Juros ou fora de competência: {self.resumo.get('Taxas_ou_fora_competencia')}")
            doc.add_paragraph(f"Documentos inválidos no cadastro: {self.resumo.get('Documentos_invalidos')}")
            doc.add_paragraph("")
            doc.add_paragraph("Gráfico de resumo:")
            doc.add_picture(chart_path, width=None)
            doc.add_paragraph("")
            doc.add_paragraph("Observações:")
            doc.add_paragraph("- Este relatório é um resumo. Os detalhes constam na planilha Excel exportada.")
            doc.save(path)
            messagebox.showinfo("Exportado", f"Relatório DOCX salvo em:
{path}
Gráfico salvo em:
{chart_path}")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao gerar DOCX: {e}")
