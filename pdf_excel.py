import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO

st.title("Extração de Dados de PDF para Excel")

# Função para converter valores numéricos do PDF para float
def converter_numero(valor):
    if not valor:
        return None
    # Remove pontos de milhar e substitui vírgula decimal por ponto
    valor = valor.replace('.', '').replace(',', '.')
    try:
        return float(valor)
    except:
        return valor  # retorna o original se não for número

# 1️⃣ Upload do PDF
uploaded_file = st.file_uploader("Selecione um arquivo PDF", type="pdf")

# 2️⃣ Seleção dos campos para extração
campos_disponiveis = ["DOTACAO", "VALOR ORÇADO", "%", "ORÇAMENTO CRIANÇA"]
campos_selecionados = st.multiselect("Escolha os campos para extrair", campos_disponiveis, default=campos_disponiveis)

if uploaded_file and campos_selecionados:
    dados = []

    # 3️⃣ Abrir o PDF
    with pdfplumber.open(uploaded_file) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if texto:
                for linha in texto.split("\n"):
                    # Regex genérica para capturar os campos básicos (pode ajustar conforme PDF)
                    match = re.search(
                        r"(\d{2}\.\d{3}\.\d{2}\.\d{3}\.\d{4}\.\d{4})\s+.*?\s+([EXNEX]+)\s+([\d\.]+)\s+(\d+)\s?%\s+([\d\.]+)", 
                        linha
                    )
                    if match:
                        linha_dados = {}
                        if "DOTACAO" in campos_selecionados:
                            linha_dados["DOTACAO"] = match.group(1)
                        if "VALOR ORÇADO" in campos_selecionados:
                            linha_dados["VALOR ORÇADO"] = converter_numero(match.group(3))
                        if "%" in campos_selecionados:
                            linha_dados["%"] = converter_numero(match.group(4))
                        if "ORÇAMENTO CRIANÇA" in campos_selecionados:
                            linha_dados["ORÇAMENTO CRIANÇA"] = converter_numero(match.group(5))
                        dados.append(linha_dados)
    
    # 4️⃣ Transformar em DataFrame
    if dados:
        df = pd.DataFrame(dados)
        st.write("Pré-visualização dos dados extraídos:")
        st.dataframe(df)

        # 5️⃣ Botão para download do Excel
        excel_buffer = BytesIO()
        df.to_excel(excel_buffer, index=False)
        st.download_button(
            label="Baixar Excel",
            data=excel_buffer,
            file_name="dados_extraidos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.warning("Nenhum dado correspondente encontrado no PDF!")
