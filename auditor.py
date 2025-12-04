
# src/auditor.py
import pandas as pd
from datetime import datetime

class AuditorFiscalBancario:
    """
    Motor de auditoria:
      - Conciliação entre extrato bancário e receitas municipais
      - Detecção de duplicidades
      - Validação completa de CPF/CNPJ
      - Padrões de PIX/transferências incomuns
      - Taxas/juros e lançamentos fora de competência
      - Exportação para Excel
    """

    # -----------------
    # Utilitários de data
    # -----------------
    def _parse_date(self, s):
        if pd.isna(s):
            return None
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                return datetime.strptime(str(s), fmt).date()
            except Exception:
                continue
        return None

    # -----------------
    # Leitura de arquivos
    # -----------------
    def load_extrato(self, path):
        df = pd.read_csv(path, sep=",", encoding="utf-8")
        df.columns = [c.strip().lower() for c in df.columns]
        if "data" in df.columns:
            df["data"] = df["data"].apply(self._parse_date)
        if "valor" in df.columns:
            df["valor"] = pd.to_numeric(df["valor"], errors="coerce")
        df["origem_arquivo"] = "extrato"
        return df

    def load_receita(self, path):
        df = pd.read_csv(path, sep=",", encoding="utf-8")
        df.columns = [c.strip().lower() for c in df.columns]
        if "datareceita" in df.columns:
            df["datareceita"] = df["datareceita"].apply(self._parse_date)
        if "valor" in df.columns:
            df["valor"] = pd.to_numeric(df["valor"], errors="coerce")
        df["origem_arquivo"] = "receita"
        return df

    def load_contribuintes(self, path):
        df = pd.read_csv(path, sep=",", encoding="utf-8")
        df.columns = [c.strip().lower() for c in df.columns]
        return df

    # -----------------
    # Validação CPF/CNPJ (com dígitos verificadores)
    # -----------------
    def _calc_dv_cpf(self, s11):
        # s11: string com 11 dígitos
        nums = [int(x) for x in s11]
        # rejeita sequências repetidas (ex.: 00000000000)
        if len(set(nums)) == 1:
            return False
        # primeiro DV
        soma = sum(n * w for n, w in zip(nums[:9], range(10, 1, -1)))
        dv1 = (soma * 10) % 11
        if dv1 == 10:
            dv1 = 0
        # segundo DV
        soma = sum(n * w for n, w in zip(nums[:9] + [dv1], range(11, 1, -1)))
        dv2 = (soma * 10) % 11
        if dv2 == 10:
            dv2 = 0
        return dv1 == nums[9] and dv2 == nums[10]

    def _calc_dv_cnpj(self, s14):
        # s14: string com 14 dígitos
        nums = [int(x) for x in s14]
        if len(set(nums)) == 1:
            return False
        pesos1 = [5,4,3,2,9,8,7,6,5,4,3,2]
        soma1 = sum(n * w for n, w in zip(nums[:12], pesos1))
        dv1 = soma1 % 11
        dv1 = 0 if dv1 < 2 else 11 - dv1
        pesos2 = [6] + pesos1
        soma2 = sum(n * w for n, w in zip(nums[:12] + [dv1], pesos2))
        dv2 = soma2 % 11
        dv2 = 0 if dv2 < 2 else 11 - dv2
        return dv1 == nums[12] and dv2 == nums[13]

    def valida_documento(self, doc):
        """Valida CPF (11 dígitos) ou CNPJ (14 dígitos) com DV."""
        if doc is None or pd.isna(doc):
            return False
        s = ''.join(c for c in str(doc) if c.isdigit())
        if len(s) == 11:
            return self._calc_dv_cpf(s)
        if len(s) == 14:
            return self._calc_dv_cnpj(s)
        return False

    def checa_ibge(self, codigo_ibge):
        try:
            s = str(codigo_ibge).strip()
            return len(s) == 7 and s.isdigit()
        except Exception:
            return False

    # -----------------
    # Regras de auditoria
    # -----------------
    def detecta_duplicidades(self, df, cols):
        subset = [c for c in cols if c in df.columns]
        if not subset:
            return pd.DataFrame(columns=df.columns)
        dups = df[df.duplicated(subset=subset, keep=False)].copy()
        dups["flag_duplicidade"] = True
        return dups

    def conciliar(self, extrato_df, receita_df):
        # Seleciona créditos do extrato
        if "tipo" in extrato_df.columns:
            credit_mask = extrato_df["tipo"].str.lower().str.contains("credit", na=False) | extrato_df["tipo"].str.lower().str.contains("crédito", na=False)
            credit = extrato_df[credit_mask].copy()
        else:
            credit = extrato_df[extrato_df["valor"] > 0].copy()
        r = receita_df.copy()
        merged = pd.merge(
            credit, r, left_on="valor", right_on="valor", how="outer", suffixes=("_extrato", "_receita"), indicator=True
        )
        # match por documento se existir
        if "documento" in merged.columns and "documento_receita" in merged.columns:
            doc_eq = merged["documento"].astype(str).str.replace(r"\D", "", regex=True) == merged["documento_receita"].astype(str).str.replace(r"\D", "", regex=True)
        else:
            doc_eq = True
        def near_dates(de, dr):
            if pd.isna(de) or pd.isna(dr):
                return False
            try:
                delta = abs((pd.to_datetime(de) - pd.to_datetime(dr)).days)
                return delta <= 3
            except Exception:
                return False
        merged["match_basico"] = merged.apply(
            lambda row: bool(doc_eq if not isinstance(doc_eq, bool) else doc_eq) and near_dates(row.get("data"), row.get("datareceita")), axis=1
        )
        merged["nao_conciliado"] = ~merged["match_basico"]
        return merged

    def padroes_pix_transfer(self, df):
        res = df.copy()
        if "historico" in res.columns:
            res["possivel_pix"] = res["historico"].str.contains("pix", case=False, na=False)
        res["repeticao_valor"] = res.duplicated(subset=["valor"], keep=False)
        return res[res["possivel_pix"] | res["repeticao_valor"]]

    def taxas_juros_competencia(self, df):
        res = df.copy()
        if "historico" in res.columns:
            res["taxa_ou_juros"] = res["historico"].str.contains("taxa|juros|tarifa", case=False, na=False)
        else:
            res["taxa_ou_juros"] = False
        if "competencia" in res.columns and "data" in res.columns:
            def comp_mismatch(row):
                if pd.isna(row["competencia"]) or pd.isna(row["data"]):
                    return False
                try:
                    comp_year, comp_month = map(int, str(row["competencia"]).split("-"))
                    return (row["data"].year != comp_year) or (row["data"].month != comp_month)
                except Exception:
                    return False
            res["fora_competencia"] = res.apply(comp_mismatch, axis=1)
        else:
            res["fora_competencia"] = False
        return res[res["taxa_ou_juros"] | res["fora_competencia"]]

    # -----------------
    # Exportação Excel
    # -----------------
    def exporta_excel(self, path_xlsx, resumo_dict, conc_df, dups_df, pix_df, taxas_df):
        with pd.ExcelWriter(path_xlsx, engine="openpyxl") as writer:
            pd.DataFrame([resumo_dict]).to_excel(writer, sheet_name="Resumo", index=False)
            if not conc_df.empty and 'nao_conciliado' in conc_df.columns:
                conc_df[conc_df['nao_conciliado'] == True].to_excel(writer, sheet_name="Nao_Conciliadas", index=False)
            else:
                conc_df.to_excel(writer, sheet_name="Nao_Conciliadas", index=False)
            dups_df.to_excel(writer, sheet_name="Duplicidades", index=False)
            pix_df.to_excel(writer, sheet_name="PIX_Incomuns", index=False)
            taxas_df.to_excel(writer, sheet_name="Taxas_Juros_Competencia", index=False)
            conc_df.to_excel(writer, sheet_name="Receita_vs_Extrato", index=False)
