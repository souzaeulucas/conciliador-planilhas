<<<<<<< HEAD
# 📊 Conciliador de Planilhas & Status (Python + Pandas)

Ferramenta em Python e Pandas para padronizar, cruzar e auditar duas planilhas (`.xlsx` ou `.csv`), identificando divergências de status, diferenças de valor e itens ausentes entre bases.

---

## 🎯 Objetivo do projeto

Este projeto foi desenvolvido para automatizar a conferência manual de planilhas e praticar:

- ✔️ Limpeza e padronização de dados com **Pandas**
- ✔️ Cruzamento externo de bases e classificação de divergências
- ✔️ Exportação de relatórios organizados em abas no Excel (`openpyxl`)

---

## 🚀 Funcionalidades

- ✔️ Leitura automática de arquivos `.xlsx` e `.csv`
- ✔️ Normalização de texto, chaves e valores numéricos
- ✔️ Identificação de `OK`, `DIVERGENCIA_STATUS`, `DIVERGENCIA_VALOR`, `SO_NA_BASE_A` e `SO_NA_BASE_B`
- ✔️ Coluna `motivo` explicando cada ocorrência
- ✔️ Exportação separada em abas (`Resumo_Geral`, `Divergencias`, `So_Na_Base_A`, `So_Na_Base_B` e `OK`)

---

## 🛠️ Tecnologias utilizadas

- Python
- Pandas
- OpenPyXL

---

## ▶️ Como executar

1. Crie e ative o ambiente virtual `.venv`
2. Instale as dependências: `pip install -r requirements.txt`
3. Coloque `base_a.xlsx` (ou `.csv`) e `base_b.xlsx` (ou `.csv`) em `data/entrada/`
4. Execute: `python src/main.py`

---

## 👨‍💻 Autor

Desenvolvido por **Lucas Souza**
- [LinkedIn: souzaeulucas](https://www.linkedin.com/in/souzaeulucas/)