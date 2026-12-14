"""App Streamlit: extração de itens de NF-e (mod. 55) a partir de vários .zip."""
import io

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from extrator_nfe import COLUNAS, _ler_zip

st.set_page_config(page_title="Extrator NF-e 55", page_icon="🧾", layout="wide")

COLUNAS_TEXTO = ["chave_acesso", "emit_cnpj", "emit_ie", "dest_cnpj_cpf", "dest_ie",
                 "cod_produto", "cfop", "ncm", "cest"]  # preservam zeros à esquerda
COLUNAS_NUM = ["quantidade", "valor_total_item"]


def processar(arquivos):
    """Lê todos os ZIPs enviados e devolve DataFrame (uma linha por item)."""
    linhas, avisos = [], []
    barra = st.progress(0.0, text="Processando...")
    for i, arq in enumerate(arquivos, start=1):
        try:
            n_antes = len(linhas)
            linhas.extend(_ler_zip(io.BytesIO(arq.getvalue()), arq.name))
            if len(linhas) == n_antes:
                avisos.append(f"{arq.name}: nenhuma NF-e modelo 55 encontrada.")
        except Exception as e:  # noqa: BLE001 - não derruba o lote por um arquivo
            avisos.append(f"{arq.name}: erro ao ler ({e}).")
        barra.progress(i / len(arquivos), text=f"Processando {arq.name} ({i}/{len(arquivos)})")
    barra.empty()

    df = pd.DataFrame(linhas, columns=COLUNAS)
    for c in COLUNAS_NUM:  # texto "10.0000" já vem com vírgula -> número
        df[c] = pd.to_numeric(df[c].str.replace(",", ".", regex=False), errors="coerce")
    return df, avisos


def para_excel(df: pd.DataFrame) -> bytes:
    """Gera .xlsx em memória (códigos como texto, cabeçalho fixo, filtros)."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Itens NFe", index=False)
        ws = xw.sheets["Itens NFe"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for idx, col in enumerate(df.columns, start=1):
            letra = get_column_letter(idx)
            if col in COLUNAS_TEXTO:
                for cel in ws[letra][1:]:
                    cel.number_format = "@"
            elif col == "quantidade":
                for cel in ws[letra][1:]:
                    cel.number_format = "#,##0.0000"
            elif col == "valor_total_item":
                for cel in ws[letra][1:]:
                    cel.number_format = "#,##0.00"
            largura = min(max(len(str(col)), *(len(str(c.value or "")) for c in ws[letra][1:200])) + 2, 50)
            ws.column_dimensions[letra].width = largura
    return buf.getvalue()


st.title("🧾 Extrator de itens de NF-e (modelo 55)")
st.caption("Envie um ou mais arquivos .zip com XMLs de NF-e. O resultado traz uma linha por item.")

arquivos = st.file_uploader("Arquivos .zip", type=["zip"], accept_multiple_files=True)
dedup = st.checkbox("Remover duplicidades (mesma chave de acesso + item em ZIPs diferentes)", value=True)

if st.button("Extrair dados", type="primary", disabled=not arquivos):
    df, avisos = processar(arquivos)
    antes = len(df)
    if dedup and not df.empty:
        df = df.drop_duplicates(subset=["chave_acesso", "item"], keep="first").reset_index(drop=True)
    st.session_state["df"] = df
    st.session_state["avisos"] = avisos
    st.session_state["removidos"] = antes - len(df)

df = st.session_state.get("df")
if df is not None:
    for a in st.session_state.get("avisos", []):
        st.warning(a)
    if df.empty:
        st.error("Nenhum item de NF-e modelo 55 encontrado nos arquivos enviados.")
    else:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("NF-e", df["chave_acesso"].nunique())
        c2.metric("Itens", len(df))
        c3.metric("Valor total", f"R$ {df['valor_total_item'].sum():,.2f}"
                  .replace(",", "X").replace(".", ",").replace("X", "."))
        c4.metric("Duplicados removidos", st.session_state.get("removidos", 0))

        st.dataframe(df, use_container_width=True, hide_index=True)
        st.download_button(
            "⬇️ Baixar Excel (.xlsx)",
            data=para_excel(df),
            file_name="itens_nfe.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
