import streamlit as st
from openpyxl import Workbook, load_workbook
import os
import pandas as pd

ARQUIVO = "gestao.xlsx"

# ---------------- CRIAR PLANILHA ----------------
def iniciar_planilha():
    if not os.path.exists(ARQUIVO):
        wb = Workbook()

        ws = wb.active
        ws.title = "Clientes"
        ws.append(["ID", "Nome", "Tipo", "Contato"])

        ws2 = wb.create_sheet("Servicos")
        ws2.append(["ID", "ClienteID", "Descricao", "Valor", "Data", "Status"])

        ws3 = wb.create_sheet("Financeiro")
        ws3.append(["Descricao", "Valor", "Tipo"])

        ws4 = wb.create_sheet("Marketing")
        ws4.append(["Conteudo", "Data"])

        wb.save(ARQUIVO)

# ---------------- MENU ----------------
st.sidebar.title("📊 Engenharia Digital")
menu = st.sidebar.selectbox(
    "Menu",
    ["Clientes", "Serviços", "Financeiro", "Marketing"]
)

iniciar_planilha()
#------------------resumo geral-----------------------
st.title("📊 Dashboard Geral")

df_clientes = pd.read_excel(ARQUIVO, sheet_name="Clientes")
df_servicos = pd.read_excel(ARQUIVO, sheet_name="Servicos")
df_fin = pd.read_excel(ARQUIVO, sheet_name="Financeiro")

# cálculos
total_clientes = len(df_clientes)
servicos_aprovados = len(df_servicos[df_servicos["Status"] == "aprovado"])

entradas = df_fin[df_fin["Tipo"] == "entrada"]["Valor"].sum()
saidas = df_fin[df_fin["Tipo"] == "saida"]["Valor"].sum()
saldo = entradas - saidas

# layout
col1, col2, col3, col4 = st.columns(4)

col1.metric("Clientes", total_clientes)
col2.metric("Serviços aprovados", servicos_aprovados)
col3.metric("Entradas", f"R$ {entradas:.2f}")
col4.metric("Saldo", f"R$ {saldo:.2f}")

# ---------------- CLIENTES ----------------
if menu == "Clientes":
    st.title("📋 Clientes")

    # -------- CADASTRAR --------
    with st.expander("➕ Cadastrar cliente"):
        nome = st.text_input("Nome")
        tipo = st.text_input("Tipo")
        contato = st.text_input("Contato")

        if st.button("Cadastrar"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Clientes"]

            ws.append([ws.max_row, nome, tipo, contato])
            wb.save(ARQUIVO)

            st.success("Cliente cadastrado!")

    # -------- LISTAR --------
    df = pd.read_excel(ARQUIVO, sheet_name="Clientes")
    st.dataframe(df)

    # -------- DELETAR --------
    st.subheader("🗑️ Apagar cliente")

    if not df.empty:
        cliente_id = st.selectbox("Selecione o ID", df["ID"])

        if st.button("Apagar"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Clientes"]

            for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
                if row[0].value == cliente_id:
                    ws.delete_rows(i)
                    wb.save(ARQUIVO)
                    st.warning("Cliente apagado!")
                    st.rerun()
# ---------------- SERVIÇOS ----------------
elif menu == "Serviços":
    st.title("📄 Serviços")

    aba = st.selectbox("Opção", ["Criar orçamento", "Aprovar serviço"])

    if aba == "Criar orçamento":
        cliente_id = st.number_input("ID do cliente", step=1)
        descricao = st.text_input("Descrição")
        valor = st.number_input("Valor", step=1.0)
        data = st.text_input("Data")

        if st.button("Salvar orçamento"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Servicos"]

            ws.append([ws.max_row, cliente_id, descricao, valor, data, "orcamento"])
            wb.save(ARQUIVO)

            st.success("Orçamento criado!")

    elif aba == "Aprovar serviço":
        id_servico = st.number_input("ID do serviço", step=1)

        if st.button("Aprovar"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Servicos"]
            ws_fin = wb["Financeiro"]

            for row in ws.iter_rows(min_row=2):
                if row[0].value == id_servico:
                    row[5].value = "aprovado"

                    ws_fin.append([
                        row[2].value,
                        row[3].value,
                        "entrada"
                    ])

                    wb.save(ARQUIVO)
                    st.success("Serviço aprovado!")
                    break

    df = pd.read_excel(ARQUIVO, sheet_name="Servicos")
    st.dataframe(df)

# ---------------- FINANCEIRO ----------------
elif menu == "Financeiro":
    st.title("💵 Financeiro")

    df = pd.read_excel(ARQUIVO, sheet_name="Financeiro")

    # -------- ADICIONAR MANUAL --------
    with st.expander("➕ Adicionar movimentação"):
        descricao = st.text_input("Descrição")
        valor = st.number_input("Valor", step=1.0)
        tipo = st.selectbox("Tipo", ["entrada", "saida"])

        if st.button("Salvar movimentação"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Financeiro"]

            ws.append([descricao, valor, tipo])
            wb.save(ARQUIVO)

            st.success("Movimentação adicionada!")
            st.rerun()

    # -------- EDITAR --------
    st.subheader("✏️ Editar registros")

    if not df.empty:
        linha = st.selectbox("Selecione a linha", df.index)

        nova_desc = st.text_input("Descrição", df.loc[linha, "Descricao"])
        novo_valor = st.number_input("Valor", value=float(df.loc[linha, "Valor"]))
        novo_tipo = st.selectbox(
            "Tipo",
            ["entrada", "saida"],
            index=0 if df.loc[linha, "Tipo"] == "entrada" else 1
        )

        if st.button("Salvar edição"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Financeiro"]

            ws.cell(row=linha + 2, column=1, value=nova_desc)
            ws.cell(row=linha + 2, column=2, value=novo_valor)
            ws.cell(row=linha + 2, column=3, value=novo_tipo)

            wb.save(ARQUIVO)
            st.success("Editado com sucesso!")
            st.rerun()

    # -------- DELETAR --------
    st.subheader("🗑️ Apagar registro")

    if not df.empty:
        linha_del = st.selectbox("Escolha para deletar", df.index, key="del")

        if st.button("Apagar"):
            wb = load_workbook(ARQUIVO)
            ws = wb["Financeiro"]

            ws.delete_rows(linha_del + 2)
            wb.save(ARQUIVO)

            st.warning("Registro apagado!")
            st.rerun()

    # -------- TABELA --------
    st.subheader("📋 Registros")
    st.dataframe(df)
# ---------------- MARKETING ----------------
elif menu == "Marketing":
    st.title("📢 Marketing")

    conteudo = st.text_input("Conteúdo do post")
    data = st.text_input("Data")

    if st.button("Salvar post"):
        wb = load_workbook(ARQUIVO)
        ws = wb["Marketing"]

        ws.append([conteudo, data])
        wb.save(ARQUIVO)

        st.success("Post salvo!")

    df = pd.read_excel(ARQUIVO, sheet_name="Marketing")
    st.dataframe(df)