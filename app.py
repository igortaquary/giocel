import io
import re
import unicodedata
from typing import List, Dict, Any

import msoffcrypto
import pandas as pd
import streamlit as st
from rapidfuzz import fuzz, process
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Busca de Produtos", page_icon="🔎", layout="wide")

st.title("🔎 Busca de Produtos")
st.caption("Encontre produtos em planilhas Excel protegidas por senha, mesmo quando os nomes não são idênticos.")

def decrypt_xlsx(file_bytes: bytes, password: str) -> bytes:
    """Descriptografa um XLSX protegido por senha de abertura, somente em memória."""
    encrypted = io.BytesIO(file_bytes)
    office_file = msoffcrypto.OfficeFile(encrypted)
    office_file.load_key(password=password)
    decrypted = io.BytesIO()
    office_file.decrypt(decrypted)
    return decrypted.getvalue()

def normalize(value: Any) -> str:
    if pd.isna(value):
        return ""
    text = str(value).lower().strip()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()

def get_excel_data(file_bytes: bytes, password: str, sheet_name: str, header_row: int):
    decrypted_bytes = decrypt_xlsx(file_bytes, password)
    # header_row é informado em base 1; pandas usa índice base 0.
    df = pd.read_excel(
        io.BytesIO(decrypted_bytes),
        sheet_name=sheet_name,
        header=header_row - 1,
        dtype=str,
        engine="openpyxl",
    ).fillna("")
    return df, decrypted_bytes

def search_products(
    queries: List[str],
    df: pd.DataFrame,
    name_col: str,
    code_col: str,
    threshold: int,
    max_results: int,
) -> pd.DataFrame:
    source_names = df[name_col].astype(str).fillna("").tolist()
    normalized_names = [normalize(x) for x in source_names]
    choices = {i: name for i, name in enumerate(normalized_names) if name}

    rows = []
    for query in queries:
        nq = normalize(query)
        if not nq:
            continue
        matches = process.extract(
            nq,
            choices,
            scorer=fuzz.WRatio,
            limit=max_results,
        )
        accepted = [(idx, score) for _, score, idx in matches if score >= threshold]
        if not accepted:
            rows.append({
                "Pesquisa": query,
                "Status": "Não encontrado",
                "Confiança": "",
                "Código": "",
                "Descrição encontrada": "",
                "Linha no Excel": "",
                "_sort": -1,
            })
            continue

        for rank, (idx, score) in enumerate(accepted, start=1):
            original_index = idx
            record = df.iloc[original_index]
            # A linha física considera a linha de cabeçalho e começa em 1.
            excel_row = header_row_global + original_index + 1
            rows.append({
                "Pesquisa": query,
                "Status": "Melhor correspondência" if rank == 1 else f"Alternativa {rank}",
                "Confiança": f"{round(score)}%",
                "Código": str(record.get(code_col, "")) if code_col else "",
                "Descrição encontrada": str(record.get(name_col, "")),
                "Linha no Excel": excel_row,
                "_sort": score,
            })
    result = pd.DataFrame(rows)
    if not result.empty:
        result = result.sort_values(by=["Pesquisa", "_sort"], ascending=[True, False])
        result = result.drop(columns=["_sort"])
    return result

def make_export(results: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        results.to_excel(writer, index=False, sheet_name="Resultados")
        ws = writer.sheets["Resultados"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="244062")
            cell.alignment = Alignment(vertical="center")
        for col_idx, col in enumerate(ws.columns, start=1):
            values = [len(str(c.value or "")) for c in col]
            width = min(max(max(values, default=10) + 2, 12), 55)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
    return output.getvalue()

with st.sidebar:
    st.header("1. Planilha")
    uploaded = st.file_uploader("Envie o arquivo Excel protegido", type=["xlsx"])
    password = st.text_input("Senha para abrir o arquivo", type="password")
    st.caption("A senha e o conteúdo do arquivo são processados durante esta sessão. Não salve a senha no código ou em repositórios.")

if uploaded:
    if not password:
        st.info("Digite a senha da planilha para continuar.")
        st.stop()

    try:
        raw_bytes = uploaded.getvalue()
        decrypted = decrypt_xlsx(raw_bytes, password)
        excel_file = pd.ExcelFile(io.BytesIO(decrypted), engine="openpyxl")
        st.success("Planilha desbloqueada com sucesso.")
    except Exception:
        st.error("Não foi possível abrir a planilha. Confira a senha e confirme que o arquivo é um .xlsx protegido por senha de abertura.")
        st.stop()

    st.header("2. Configure os dados")
    c1, c2, c3 = st.columns(3)
    with c1:
        sheet_name = st.selectbox("Aba da planilha", excel_file.sheet_names)
    with c2:
        header_row = st.number_input("Linha do cabeçalho", min_value=1, value=1, step=1)
    with c3:
        threshold = st.slider("Similaridade mínima", min_value=40, max_value=100, value=70, step=5)

    try:
        df = pd.read_excel(
            io.BytesIO(decrypted),
            sheet_name=sheet_name,
            header=int(header_row) - 1,
            dtype=str,
            engine="openpyxl",
        ).fillna("")
    except Exception as exc:
        st.error(f"Não foi possível ler a aba selecionada: {exc}")
        st.stop()

    if df.empty or len(df.columns) == 0:
        st.warning("A aba selecionada não contém dados.")
        st.stop()

    col1, col2 = st.columns(2)
    with col1:
        name_col = st.selectbox("Coluna com nome/descrição do produto", options=list(df.columns))
    with col2:
        code_options = ["(Não possui código)"] + list(df.columns)
        code_col_choice = st.selectbox("Coluna com código do produto", options=code_options)
    code_col = "" if code_col_choice == "(Não possui código)" else code_col_choice

    st.caption(f"{len(df):,} linhas de dados encontradas na aba **{sheet_name}**.")
    with st.expander("Visualizar amostra da planilha"):
        st.dataframe(df.head(10), use_container_width=True)

    st.header("3. Produtos que deseja encontrar")
    queries_text = st.text_area(
        "Cole um produto por linha",
        height=170,
        placeholder="Mouse Logitech bluetooth\nMonitor Dell 24 polegadas\nCabo HDMI 4K",
    )
    max_results = st.selectbox("Máximo de correspondências por pesquisa", [1, 3, 5], index=1)

    if st.button("🔎 Buscar produtos", type="primary", use_container_width=True):
        queries = [line.strip() for line in queries_text.splitlines() if line.strip()]
        if not queries:
            st.warning("Digite pelo menos um produto para pesquisar.")
        else:
            header_row_global = int(header_row)
            # A função usa este valor para calcular a linha física no Excel.
            globals()["header_row_global"] = header_row_global
            selected_code_col = code_col if code_col else None
            results = search_products(
                queries=queries,
                df=df,
                name_col=name_col,
                code_col=selected_code_col,
                threshold=threshold,
                max_results=max_results,
            )
            st.session_state["search_results"] = results
            st.session_state["search_count"] = len(queries)

if "search_results" in st.session_state:
    results = st.session_state["search_results"]
    st.header("4. Resultados")
    found = results[results["Status"] != "Não encontrado"]["Pesquisa"].nunique()
    total = st.session_state.get("search_count", 0)
    m1, m2, m3 = st.columns(3)
    m1.metric("Pesquisas realizadas", total)
    m2.metric("Pesquisas com resultado", found)
    m3.metric("Não encontradas", total - found)
    st.dataframe(results, use_container_width=True, hide_index=True)
    st.download_button(
        "⬇️ Baixar resultados em Excel",
        data=make_export(results),
        file_name="resultados_busca_produtos.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
else:
    st.info("Comece enviando sua planilha na barra lateral.")
