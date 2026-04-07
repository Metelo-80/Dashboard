import io
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ==========================================================
# CONFIGURAÇÃO DA PÁGINA
# ==========================================================
st.set_page_config(
    page_title="Dashboard RTA",
    page_icon="📊",
    layout="wide"
)

# ==========================================================
# CAMINHOS DOS ARQUIVOS
# ==========================================================
# Deixe os arquivos na mesma pasta do script
file_path = "RTA.xlsx"
logo_path = "Prancheta 1.jpg"

# Se quiser usar caminho completo, troque aqui:
# file_path = r"C:\dashboard_rta\RTA.xlsx"
# logo_path = r"C:\dashboard_rta\Prancheta 1.jpg"

# ==========================================================
# CORES GEOGIS
# ==========================================================
COR_PRINCIPAL = "#4B516B"
COR_DESTAQUE = "#9CB12C"
COR_FUNDO = "#F7F8FA"
COR_TEXTO = "#273043"
COR_NEUTRA = "#C9CDD6"

# ==========================================================
# ESTILO VISUAL
# ==========================================================
st.markdown(f"""
<style>
.main {{
    background-color: {COR_FUNDO};
}}
.block-container {{
    padding-top: 1.2rem;
    padding-bottom: 1rem;
}}
h1, h2, h3 {{
    color: {COR_TEXTO};
}}
[data-testid="stMetricValue"] {{
    font-size: 2rem;
    color: {COR_PRINCIPAL};
}}
[data-testid="stMetricLabel"] {{
    font-size: 0.95rem;
    color: {COR_TEXTO};
}}
div[data-testid="stSidebar"] {{
    background-color: #EEF1F5;
}}
</style>
""", unsafe_allow_html=True)

# ==========================================================
# LEITURA DO EXCEL
# ==========================================================
try:
    df = pd.read_excel(file_path, sheet_name="Base")
except Exception as e:
    st.error("Erro ao abrir o arquivo Excel.")
    st.write(e)
    st.stop()

# ==========================================================
# LIMPEZA DAS COLUNAS
# ==========================================================
df.columns = (
    df.columns
    .str.strip()
    .str.lower()
    .str.replace(":", "", regex=False)
    .str.replace("ç", "c", regex=False)
    .str.replace("ã", "a", regex=False)
    .str.replace("á", "a", regex=False)
    .str.replace("é", "e", regex=False)
    .str.replace("í", "i", regex=False)
    .str.replace("ó", "o", regex=False)
    .str.replace("ú", "u", regex=False)
)

# ==========================================================
# COLUNAS ESPERADAS
# ==========================================================
col_contrato = "contrato"
col_cidade = "cidade"
col_bairro = "bairro"
col_relatorio = "relatorio ambiental"
col_elaborado = "elaborado por"
col_fotos = "fotos"
col_ambiental = "possui ambiental"

colunas_necessarias = [
    col_contrato,
    col_cidade,
    col_bairro,
    col_relatorio,
    col_elaborado,
    col_fotos,
    col_ambiental,
]

faltando = [c for c in colunas_necessarias if c not in df.columns]

if faltando:
    st.error("As seguintes colunas não foram encontradas:")
    st.write(faltando)
    st.write("Colunas disponíveis:")
    st.write(df.columns.tolist())
    st.stop()

# ==========================================================
# PADRONIZAÇÃO DOS DADOS
# ==========================================================
for col in [col_contrato, col_cidade, col_bairro, col_relatorio, col_elaborado, col_fotos, col_ambiental]:
    df[col] = df[col].fillna("").astype(str).str.strip()

df[col_elaborado] = df[col_elaborado].replace("", "Não informado")
df[col_cidade] = df[col_cidade].replace("", "Não informado")
df[col_bairro] = df[col_bairro].replace("", "Não informado")
df[col_fotos] = df[col_fotos].replace("", "Não informado")
df[col_ambiental] = df[col_ambiental].replace("", "Não informado")
df[col_relatorio] = df[col_relatorio].replace("", "Não informado")

def classificar_foto(valor):
    v = str(valor).strip().lower()
    if v == "sim":
        return "Com foto"
    if v in ["nao", "não"]:
        return "Sem foto"
    return "Não informado"

def classificar_ambiental(valor):
    v = str(valor).strip().lower()
    if v == "sim":
        return "Possui ambiental"
    if v in ["nao", "não"]:
        return "Não possui ambiental"
    return "Não informado"

def classificar_relatorio(valor):
    v = str(valor).strip().lower()
    if v == "sim":
        return "Relatório realizado"
    if v in ["nao", "não"]:
        return "Relatório não realizado"
    return "Não informado"

df["status foto"] = df[col_fotos].apply(classificar_foto)
df["status ambiental"] = df[col_ambiental].apply(classificar_ambiental)
df["status relatorio"] = df[col_relatorio].apply(classificar_relatorio)

# ==========================================================
# CABEÇALHO
# ==========================================================
c_logo, c_titulo = st.columns([1, 4])

with c_logo:
    if Path(logo_path).exists():
        st.image(logo_path, width=190)

with c_titulo:
    st.title("Dashboard de Relatórios Ambientais")
    st.caption("Painel corporativo com identidade visual GeOGIS")

st.divider()

# ==========================================================
# SIDEBAR - FILTROS
# ==========================================================
st.sidebar.header("Filtros")

contratos = sorted([x for x in df[col_contrato].unique().tolist() if x != ""])
cidades = sorted(df[col_cidade].unique().tolist())
elaboradores = sorted(df[col_elaborado].unique().tolist())

filtro_contrato = st.sidebar.multiselect("Contrato", contratos)
filtro_cidade = st.sidebar.multiselect("Cidade", cidades)
filtro_elaborado = st.sidebar.multiselect("Elaborado por", elaboradores)

st.sidebar.divider()
titulo_personalizado = st.sidebar.text_input("Título complementar", value="Resumo Gerencial")
observacao = st.sidebar.text_area(
    "Observações",
    value="Painel consolidado para acompanhamento de relatórios ambientais por cidade, responsável, fotos e situação do relatório."
)
mostrar_base = st.sidebar.checkbox("Mostrar base filtrada", value=True)

# ==========================================================
# FILTRAGEM
# ==========================================================
df_filtrado = df.copy()

if filtro_contrato:
    df_filtrado = df_filtrado[df_filtrado[col_contrato].isin(filtro_contrato)]

if filtro_cidade:
    df_filtrado = df_filtrado[df_filtrado[col_cidade].isin(filtro_cidade)]

if filtro_elaborado:
    df_filtrado = df_filtrado[df_filtrado[col_elaborado].isin(filtro_elaborado)]

# ==========================================================
# RESUMOS PRINCIPAIS
# ==========================================================
resumo_cidade = (
    df_filtrado
    .groupby(col_cidade, dropna=False)
    .size()
    .reset_index(name="quantidade")
    .sort_values("quantidade", ascending=False)
)

resumo_elaborador = (
    df_filtrado
    .groupby(col_elaborado, dropna=False)
    .size()
    .reset_index(name="quantidade")
    .sort_values("quantidade", ascending=False)
)

# ==========================================================
# RESUMOS DE FOTOS
# ==========================================================
resumo_fotos = (
    df_filtrado["status foto"]
    .value_counts(dropna=False)
    .rename_axis("status foto")
    .reset_index(name="quantidade")
)

fotos_por_cidade = (
    df_filtrado
    .groupby([col_cidade, "status foto"], dropna=False)
    .size()
    .reset_index(name="quantidade")
    .sort_values([col_cidade, "quantidade"], ascending=[True, False])
)

# ==========================================================
# BAIRROS SEM FOTO + POSSUI AMBIENTAL
# ==========================================================
bairros_sem_foto_com_ambiental = (
    df_filtrado[
        (df_filtrado["status foto"] == "Sem foto") &
        (df_filtrado["status ambiental"] == "Possui ambiental")
    ][
        [col_contrato, col_cidade, col_bairro, col_elaborado, col_fotos, col_ambiental]
    ]
    .drop_duplicates()
    .sort_values([col_cidade, col_bairro])
    .reset_index(drop=True)
)

# ==========================================================
# COM FOTO + RELATÓRIO NÃO REALIZADO
# ==========================================================
com_foto_sem_relatorio = (
    df_filtrado[
        (df_filtrado["status foto"] == "Com foto") &
        (df_filtrado["status relatorio"] == "Relatório não realizado")
    ][
        [col_contrato, col_cidade, col_bairro, col_elaborado, col_fotos, col_relatorio]
    ]
    .drop_duplicates()
    .sort_values([col_cidade, col_bairro])
    .reset_index(drop=True)
)

# ==========================================================
# BAIRROS POR ELABORADOR
# ==========================================================
bairros_por_elaborador = (
    df_filtrado
    .groupby(col_elaborado)[col_bairro]
    .apply(lambda x: ", ".join(sorted(set([i for i in x if i and i != "Não informado"]))))
    .reset_index(name="bairros")
)

qtd_bairros_por_elaborador = (
    df_filtrado
    .groupby(col_elaborado)[col_bairro]
    .nunique()
    .reset_index(name="quantidade_bairros")
    .sort_values("quantidade_bairros", ascending=False)
)

# ==========================================================
# BLOCO INFORMATIVO
# ==========================================================
st.subheader(titulo_personalizado)

info1, info2 = st.columns([2, 1])

with info1:
    st.info(observacao)

with info2:
    st.markdown("**Leitura atual**")
    st.write(f"Registros filtrados: **{len(df_filtrado)}**")
    st.write(f"Cidades filtradas: **{df_filtrado[col_cidade].nunique()}**")
    st.write(f"Elaboradores filtrados: **{df_filtrado[col_elaborado].nunique()}**")

# ==========================================================
# KPIs
# ==========================================================
total_com_foto = (df_filtrado["status foto"] == "Com foto").sum()
total_sem_foto = (df_filtrado["status foto"] == "Sem foto").sum()

k1, k2, k3, k4 = st.columns(4)
k1.metric("Total de Registros", len(df_filtrado))
k2.metric("Total de Cidades", int(df_filtrado[col_cidade].nunique()))
k3.metric("Com Foto", int(total_com_foto))
k4.metric("Sem Foto", int(total_sem_foto))

st.divider()

# ==========================================================
# GRÁFICOS PRINCIPAIS
# ==========================================================
g1, g2 = st.columns(2)

with g1:
    st.subheader("Quantidade de Relatórios por Cidade")
    fig_cidade = px.bar(
        resumo_cidade,
        x="quantidade",
        y=col_cidade,
        orientation="h",
        text="quantidade"
    )
    fig_cidade.update_traces(
        textposition="outside",
        marker_color=COR_PRINCIPAL
    )
    fig_cidade.update_layout(
        xaxis_title="Quantidade",
        yaxis_title="Cidade",
        showlegend=False,
        height=500,
        plot_bgcolor="white",
        paper_bgcolor="white",
        font=dict(color=COR_TEXTO),
        yaxis=dict(categoryorder="total ascending")
    )
    st.plotly_chart(fig_cidade, use_container_width=True)

with g2:
    st.subheader("Quantidade por Elaborador")
    fig_elaborador = px.bar(
        resumo_elaborador,
        x="quantidade",
        y=col_elaborado,
        orientation="h",
        text="quantidade"
    )
    fig_elaborador.update_traces(
        textposition="outside",
        marker_color=COR_DESTAQUE
    )
    fig_elaborador.update_layout(
        xaxis_title="Quantidade",
        yaxis_title="Elaborado por",
        showlegend=False,
        height=500,
        plot_bgcolor="white",
        paper_bgcolor="white",
        font=dict(color=COR_TEXTO),
        yaxis=dict(categoryorder="total ascending")
    )
    st.plotly_chart(fig_elaborador, use_container_width=True)

# ==========================================================
# BLOCO DE FOTOS
# ==========================================================
st.divider()
st.subheader("Fotos")

f1, f2 = st.columns([1, 2])

with f1:
    fig_fotos = px.pie(
        resumo_fotos,
        names="status foto",
        values="quantidade",
        hole=0.55
    )
    mapa_cores_pizza = {
        "Com foto": COR_DESTAQUE,
        "Sem foto": COR_PRINCIPAL,
        "Não informado": COR_NEUTRA
    }
    fig_fotos.update_traces(
        marker=dict(colors=[mapa_cores_pizza.get(v, COR_NEUTRA) for v in resumo_fotos["status foto"]])
    )
    fig_fotos.update_layout(
        height=320,
        paper_bgcolor="white",
        font=dict(color=COR_TEXTO),
        legend_title_text="Status"
    )
    st.plotly_chart(fig_fotos, use_container_width=True)

with f2:
    fig_fotos_cidade = px.bar(
        fotos_por_cidade,
        x=col_cidade,
        y="quantidade",
        color="status foto",
        barmode="group",
        text="quantidade",
        color_discrete_map={
            "Com foto": COR_DESTAQUE,
            "Sem foto": COR_PRINCIPAL,
            "Não informado": COR_NEUTRA
        }
    )
    fig_fotos_cidade.update_traces(textposition="outside")
    fig_fotos_cidade.update_layout(
        height=320,
        xaxis_title="Cidade",
        yaxis_title="Quantidade",
        plot_bgcolor="white",
        paper_bgcolor="white",
        font=dict(color=COR_TEXTO)
    )
    st.plotly_chart(fig_fotos_cidade, use_container_width=True)

with st.expander("Ver bairros sem foto que possuem ambiental"):
    if len(bairros_sem_foto_com_ambiental) > 0:
        st.dataframe(bairros_sem_foto_com_ambiental, use_container_width=True)
    else:
        st.success("Nenhum registro encontrado.")

# ==========================================================
# BLOCO: COM FOTO E SEM RELATÓRIO
# ==========================================================
st.divider()
st.subheader("Com foto, porém sem relatório realizado")

if len(com_foto_sem_relatorio) > 0:
    st.dataframe(com_foto_sem_relatorio, use_container_width=True)
else:
    st.success("Nenhum registro encontrado.")

# ==========================================================
# BLOCO DE BAIRROS POR ELABORADOR
# ==========================================================
st.divider()
st.subheader("Bairros por Elaborador")

b1, b2 = st.columns([1, 2])

with b1:
    fig_bairros = px.bar(
        qtd_bairros_por_elaborador,
        x="quantidade_bairros",
        y=col_elaborado,
        orientation="h",
        text="quantidade_bairros"
    )
    fig_bairros.update_traces(
        textposition="outside",
        marker_color=COR_PRINCIPAL
    )
    fig_bairros.update_layout(
        height=350,
        xaxis_title="Quantidade de bairros",
        yaxis_title="Elaborado por",
        showlegend=False,
        plot_bgcolor="white",
        paper_bgcolor="white",
        font=dict(color=COR_TEXTO),
        yaxis=dict(categoryorder="total ascending")
    )
    st.plotly_chart(fig_bairros, use_container_width=True)

with b2:
    st.markdown("**Resumo de bairros por pessoa**")
    st.dataframe(qtd_bairros_por_elaborador, use_container_width=True)

with st.expander("Ver lista completa de bairros por elaborador"):
    st.dataframe(bairros_por_elaborador, use_container_width=True)

# ==========================================================
# BASE FILTRADA
# ==========================================================
if mostrar_base:
    st.divider()
    st.subheader("Base Filtrada")

    colunas_exibir = [
        col_contrato,
        col_cidade,
        col_bairro,
        col_relatorio,
        col_elaborado,
        col_fotos,
        col_ambiental,
        "status foto",
        "status ambiental",
        "status relatorio",
    ]
    colunas_exibir = [c for c in colunas_exibir if c in df_filtrado.columns]

    st.dataframe(df_filtrado[colunas_exibir], use_container_width=True)

# ==========================================================
# EXPORTAÇÃO XLSX ORGANIZADA
# ==========================================================
st.divider()
st.subheader("📥 Exportar planilha organizada")

def ajustar_largura_colunas(ws):
    for col_cells in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_length + 2, 40)

def estilizar_aba_openpyxl(ws, titulo):
    ws.insert_rows(1)
    ws["A1"] = titulo
    ws["A1"].font = Font(bold=True, color="FFFFFF", size=12)
    ws["A1"].fill = PatternFill("solid", fgColor="4B516B")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    max_col = ws.max_column
    if max_col > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)

    for cell in ws[2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="9CB12C")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = ws.dimensions
    ajustar_largura_colunas(ws)

def gerar_xlsx_organizado():
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_filtrado.to_excel(writer, index=False, sheet_name="Base Filtrada")
        resumo_cidade.to_excel(writer, index=False, sheet_name="Resumo Cidade")
        resumo_elaborador.to_excel(writer, index=False, sheet_name="Resumo Elaborador")
        bairros_sem_foto_com_ambiental.to_excel(writer, index=False, sheet_name="Sem Foto c Ambiental")
        com_foto_sem_relatorio.to_excel(writer, index=False, sheet_name="Foto s Relatorio")

        workbook = writer.book
        estilizar_aba_openpyxl(workbook["Base Filtrada"], "Base Filtrada")
        estilizar_aba_openpyxl(workbook["Resumo Cidade"], "Resumo por Cidade")
        estilizar_aba_openpyxl(workbook["Resumo Elaborador"], "Resumo por Elaborador")
        estilizar_aba_openpyxl(workbook["Sem Foto c Ambiental"], "Bairros sem foto que possuem ambiental")
        estilizar_aba_openpyxl(workbook["Foto s Relatorio"], "Com foto, mas sem relatório realizado")

    output.seek(0)
    return output

arquivo_xlsx = gerar_xlsx_organizado()

st.download_button(
    label="Baixar planilha organizada em XLSX",
    data=arquivo_xlsx,
    file_name="dashboard_rta_organizado.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)