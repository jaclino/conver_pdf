# 📄 Extração de Dados - Relatório de Baixas IPTU

Aplicação em **Python + Streamlit** para extração automática de informações de relatórios de **Baixas de IPTU** em formato PDF.  
O sistema utiliza **expressões regulares (regex)** e a biblioteca **pdfplumber** para capturar e estruturar os dados em uma tabela que pode ser exportada para Excel.

---

## 🚀 Funcionalidades

- Upload de arquivos PDF contendo relatórios de Baixas IPTU.
- Extração automática de:
  - Ano, CD, SD, Parcela, Receita.
  - Valores de Principal, Juros, Multa, Correção, Desconto.
  - Totais: Calculado, Pago, Diferença e Estorno.
  - Informações adicionais: Lote, Datas de Movimento/Pagamento/Vencimento.
  - Identificação de Contribuinte: Cadastro, CPF e Nome.
- Pré-visualização dos dados em uma tabela interativa.
- Exportação dos resultados para **Excel (.xlsx)**.

---

## 🛠️ Tecnologias Utilizadas

- [Python 3.9+](https://www.python.org/)
- [Streamlit](https://streamlit.io/) → interface web interativa
- [pdfplumber](https://github.com/jsvine/pdfplumber) → extração de texto de PDFs
- [pandas](https://pandas.pydata.org/) → manipulação de dados
- [openpyxl](https://openpyxl.readthedocs.io/) → exportação para Excel
- [re (Regex)](https://docs.python.org/3/library/re.html) → tratamento dos padrões no texto

---

## 📦 Instalação

Clone este repositório:

```bash
git clone https://github.com/seu-usuario/baixas-iptu-extrator.git
cd baixas-iptu-extrator

Crie um ambiente virtual (opcional, mas recomendado):
python -m venv venv
source venv/bin/activate   # Linux/Mac
venv\Scripts\activate      # Windows

Instale as dependências:
pip install -r requirements.txt

▶️ Como Executar

No terminal, execute:

streamlit run app.py
📦 baixas-iptu-extrator
├── app.py              # Código principal da aplicação
├── requirements.txt    # Dependências do projeto
├── README.md           # Documentação do projeto
📝 Exemplo de Uso

Faça upload de um PDF do relatório de baixas.

O sistema exibirá os dados extraídos:

Informações de pagamento

Dados do contribuinte

Valores detalhados (Principal, Juros, Multa etc.)

Clique em Baixar Excel para salvar os dados estruturados.
⚠️ Observações Importantes

O layout do PDF precisa seguir o padrão do relatório de Baixas IPTU para que a extração funcione corretamente.

Caso nenhum dado seja encontrado, tente ajustar o x_tolerance e y_tolerance no código (valores padrão: 1).

A precisão da extração depende diretamente da formatação do PDF.

📌 Futuras Melhorias

Permitir seleção das colunas desejadas para exportação.

Suporte a outros relatórios (ex.: Alvarás, Livros).

Configuração de parâmetros de tolerância diretamente pela interface.

👨‍💻 Autor

Desenvolvido por Seu Jackson

📧 Contato: jaclino@gitub.com


