import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO

st.title("Extração de Dados do PDF")

def converter_numero(valor):
    if not valor:
        return None
    valor = valor.replace('.', '').replace(',', '.')
    try:
        return float(valor)
    except ValueError:
        return None

uploaded_file = st.file_uploader("Selecione um arquivo PDF", type="pdf")

if uploaded_file:
    nome_arquivo = uploaded_file.name.lower()

    # ============================
    # CASO 1: Começa com "baixa"
    # ============================
    if nome_arquivo.startswith("baixa"):
        dados = []
        lote_atual, pagamento_info, bloqueto_info = None, {}, {}

        padrao_item = re.compile(
            r"^(\d{4})\s+(\d+)\s+(\d+)\s+(\d+)\s+(\S+)\s+"
            r"([\d,\.]+)\s+([\d,\.]+)\s+([\d,\.]+)\s+([\d,\.]+)\s+([\d,\.]+)\s+"
            r"([\d,\.]+)\s*([\d,\.]+)\s*([\d,\.]+)\s*([\d,\.]+)"
        )

        with pdfplumber.open(uploaded_file) as pdf:
            for pagina in pdf.pages:
                texto = pagina.extract_text(x_tolerance=1, y_tolerance=1)
                if texto:
                    for linha in texto.split("\n"):
                        linha = linha.strip()
                        if not linha:
                            continue

                        # Lote
                        if linha.startswith("Lote pref:"):
                            lote_atual = linha

                        # Pagamento
                        elif linha.startswith("Data Movimento:"):
                            pagamento_info = {}
                            pagamento_info["Data Movimento"] = re.search(r"Data Movimento: (\d{2}/\d{2}/\d{4})", linha).group(1)
                            pagamento_info["Data Pagto"] = re.search(r"Data Pagto: (\d{2}/\d{2}/\d{4})", linha).group(1)
                            pagamento_info["Pagamento"] = re.search(r"Pagamento: (\d+)", linha).group(1)
                            pagamento_info["Data Vencimento"] = re.search(r"Data Vencimento: (\d{2}/\d{2}/\d{4})", linha).group(1)
                            usuario = re.search(r"Usuário do Pagamento: (\w+)", linha)
                            pagamento_info["Usuário"] = usuario.group(1) if usuario else None

                        # Bloqueto + Cadastro + Nome + CPF
                        elif linha.startswith("Bloqueto:"):
                            bloqueto_info = {}
                            bloqueto_info["Bloqueto"] = re.search(r"Bloqueto: (\S+)", linha).group(1)
                            cadastro = re.search(r"Cadastro: (\d+)", linha)
                            if cadastro:
                                bloqueto_info["Cadastro"] = cadastro.group(1)

                            cpf_match = re.search(r"CPF:\s*([\d\.\-]+)", linha)
                            if cpf_match:
                                bloqueto_info["CPF"] = cpf_match.group(1)
                                nome_match = re.search(r"Cadastro:\s*\d+\s*-\s*\d+\s*(.*?)\s*CPF:", linha)
                                bloqueto_info["Nome"] = nome_match.group(1).strip() if nome_match else None
                            else:
                                bloqueto_info["CPF"] = None
                                bloqueto_info["Nome"] = None

                        # Itens
                        else:
                            m = padrao_item.match(linha)
                            if m:
                                item = {
                                    "Ano": m.group(1),
                                    "CD": m.group(2),
                                    "SD": m.group(3),
                                    "Parc.": m.group(4),
                                    "Rec.": m.group(5),
                                    "Principal": converter_numero(m.group(6)),
                                    "Juros": converter_numero(m.group(7)),
                                    "Multa": converter_numero(m.group(8)),
                                    "Correção": converter_numero(m.group(9)),
                                    "Desconto": converter_numero(m.group(10)),
                                    "Calculado": converter_numero(m.group(11)),
                                    "Pago": converter_numero(m.group(12)),
                                    "Dif.": converter_numero(m.group(13)),
                                    "Estorno": converter_numero(m.group(14)),
                                    "Lote": lote_atual,
                                    **pagamento_info,
                                    **bloqueto_info
                                }
                                dados.append(item)

        if dados:
            df = pd.DataFrame(dados)

            colunas_escolhidas = st.multiselect(
                "Selecione as colunas para visualizar/exportar (Baixa):",
                options=list(df.columns),
                default=list(df.columns)
            )
            df_filtrado = df[colunas_escolhidas]

            st.dataframe(df_filtrado)

            excel_buffer = BytesIO()
            df_filtrado.to_excel(excel_buffer, index=False)
            excel_buffer.seek(0)
            st.download_button(
                label="Baixar Excel",
                data=excel_buffer,
                file_name="baixas_iptu.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("⚠️ Nenhum dado encontrado! Tente ajustar o `x_tolerance` ou `y_tolerance` no pdfplumber.")


    # ============================
    # CASO 2: Começa com "alvara"
    # ============================
    elif nome_arquivo.startswith("alvara"):
        padrao_item = re.compile(
            r"^(\d{4})\s+"
            r"(\d+)\s+"
            r"([\w\.\-()\/ ]+?)"
            r"(\d+)\s+"
            r"(\d+)\s+"
            r"([A-Za-z0-9\.\-/]+(?:\s+[A-Za-z0-9\.\-/]+)*)\s+"
            r"(\d{2}/\d{2}/\d{4})\s+"
            r"(\d+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)$"
        )
        regex_cadastro = re.compile(r"Tipo/Cadastro:\s*(.+)")
        regex_cnpj = re.compile(r"(?:CNPJ|CPF):\s*([\d\./\-]+)")
        regex_ender = re.compile(r"Ender\. Contrib\.\:\s*(.+)")

        dados = []
        with pdfplumber.open(uploaded_file) as pdf:
            cadastro_atual = cnpj_atual = ender_atual = None

            for pagina in pdf.pages:
                texto = pagina.extract_text(x_tolerance=1, y_tolerance=1)
                if not texto:
                    continue
                for linha in texto.split("\n"):
                    m_cad = regex_cadastro.search(linha)
                    if m_cad:
                        cadastro_atual = m_cad.group(1).strip()
                        continue
                    m_cnpj = regex_cnpj.search(linha)
                    if m_cnpj:
                        cnpj_atual = m_cnpj.group(1).strip()
                        continue
                    m_ender = regex_ender.search(linha)
                    if m_ender:
                        ender_atual = m_ender.group(1).split("Comp.:")[0].strip()
                        continue
                    m = padrao_item.match(linha)
                    if m:
                        item = {
                            "Ex": m.group(1),
                            "Div": m.group(2),
                            "DescricaoDivida": m.group(3),
                            "Sub": m.group(4),
                            "Parcela": m.group(5),
                            "Situacao": m.group(6),
                            "Vencimento": m.group(7),
                            "Atraso": m.group(8),
                            "VlrPrincipal": m.group(9),
                            "Multa": m.group(10),
                            "Juros": m.group(11),
                            "Correcao": m.group(12),
                            "Desconto": m.group(13),
                            "Total": m.group(14),
                            "TipoCadastro": cadastro_atual,
                            "CNPJ_CPF": cnpj_atual,
                            "EnderecoContrib": ender_atual,
                        }
                        dados.append(item)

        if dados:
            df = pd.DataFrame(dados)

            colunas_escolhidas = st.multiselect(
                "Selecione as colunas para visualizar/exportar (Alvará):",
                options=list(df.columns),
                default=list(df.columns)
            )
            df_filtrado = df[colunas_escolhidas]

            st.dataframe(df_filtrado)

            output = BytesIO()
            df_filtrado.to_excel(output, index=False, engine="openpyxl")
            st.download_button(
                label="Baixar Excel",
                data=output.getvalue(),
                file_name="saida_alvara.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.warning("⚠️ Nenhum dado encontrado no PDF (ALVARÁ)!")

    # ============================
    # CASO 3: Começa com "livro"
    # ============================
    elif nome_arquivo.startswith("livro"):
        datas_encontradas = []

        dados_iniciais = re.compile(
            r"(\d{2}/\d{2}/\d{4})"
            r".*?"
            r"(\d{2}/\d{2}/\d{4})"
            r".*?"
            r"(\d{3}\.\d{3}\.\d{3}-\d{2}|"
            r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})$"
        )
        val_divida = re.compile(
            r"(\d{2}/\d{2}/\d{4})"
            r"(?:\s+\d{2}:\d{2}:\d{2})?"
            r"\s+([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)\s+"
            r"([\d\.,]+)"
        )

        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                linhas = page.extract_text().split("\n")

                for i, linha in enumerate(linhas):
                    match = dados_iniciais.search(linha)
                    if match:
                        data_termo = match.group(1)
                        data_abertura = match.group(2)
                        cpf_cnpj = match.group(3)
                        nome = linhas[i + 1] if i + 1 < len(linhas) else ""
                        linha_pr = linhas[i + 2] if i + 2 < len(linhas) else ""
                        match_pr = re.search(r"PR\s+([A-Za-zÀ-ÿ\.\s-]{1,20})", linha_pr)
                        divida = match_pr.group(1) if match_pr else ""
                        linha_valores = linhas[i + 3] if i + 3 < len(linhas) else ""
                        match_valores = val_divida.search(linha_valores)
                        if match_valores:
                            data_vencimento = match_valores.group(1)
                            vl_original = match_valores.group(2)
                            atual_monet = match_valores.group(3)
                            juros = match_valores.group(4)
                            multa = match_valores.group(5)
                            consolidado = match_valores.group(6)
                        else:
                            data_vencimento = vl_original = atual_monet = juros = multa = consolidado = ""
                        datas_encontradas.append([
                            data_termo, data_abertura, cpf_cnpj, nome, divida,
                            data_vencimento, vl_original, atual_monet, juros, multa, consolidado
                        ])

        if datas_encontradas:
            df = pd.DataFrame(datas_encontradas, columns=[
                "Data_Termo", "Data_Abertura", "CPF/CNPJ", "Nome", "Dívida",
                "Data_Vencimento", "Vlr_Original", "Atual_Monet", "Juros", "Multa", "Consolidado"
            ])

            colunas_escolhidas = st.multiselect(
                "Selecione as colunas para visualizar/exportar (Livro):",
                options=list(df.columns),
                default=list(df.columns)
            )
            df_filtrado = df[colunas_escolhidas]

            st.dataframe(df_filtrado)

            output = BytesIO()
            df_filtrado.to_excel(output, index=False, engine="openpyxl")
            st.download_button(
                label="Baixar Excel",
                data=output.getvalue(),
                file_name="saida_livro.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.warning("⚠️ Nenhum dado encontrado no PDF (LIVRO)!")

    else:
        st.error("⚠️ Nome de arquivo não reconhecido! Use arquivos que comecem com: BAIXA, ALVARA ou LIVRO.")
