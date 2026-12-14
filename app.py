"""App Streamlit: extração de itens de NF-e (mod. 55) a partir de vários .zip."""
import io

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from extrator_nfe import COLUNAS, _ler_zip

st.set_page_config(page_title="Extrator NF-e 55", page_icon="🧾", layout="wide")

# Impede o tradutor do navegador de alterar a página (causa o erro "removeChild").
components.html(
    """<script>
    const d = window.parent.document;
    d.documentElement.setAttribute('translate', 'no');
    d.documentElement.classList.add('notranslate');
    if (!d.querySelector('meta[name=google]')) {
        const m = d.createElement('meta'); m.name = 'google'; m.content = 'notranslate';
        d.head.appendChild(m);
    }
    </script>""",
    height=0,
)

COLUNAS_TEXTO = ["chave_acesso", "emit_cnpj", "emit_ie", "dest_cnpj_cpf", "dest_ie",
                 "cod_produto", "cfop", "ncm", "cest"]
COLUNAS_NUM = ["quantidade", "valor_total_item"]
LIMITE_PREVIA = 1000          # linhas exibidas na tela
LIMITE_LINHAS_XLSX = 1_000_000  # limite do Excel é 1.048.576 por aba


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
    for c in COLUNAS_NUM:
        df[c] = pd.to_numeric(df[c].str.replace(",", ".", regex=False), errors="coerce")
    return df, avisos


def para_excel(df: pd.DataFrame) -> bytes:
    """Gera .xlsx em memória (rápido, xlsxwriter). Divide em abas se passar do limite."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as xw:
        wb = xw.book
        f_txt = wb.add_format({"num_format": "@"})
        f_qtd = wb.add_format({"num_format": "#,##0.0000"})
        f_val = wb.add_format({"num_format": "#,##0.00"})
        partes = [df.iloc[i:i + LIMITE_LINHAS_XLSX] for i in range(0, max(len(df), 1), LIMITE_LINHAS_XLSX)]
        for n, parte in enumerate(partes, start=1):
            aba = "Itens NFe" if len(partes) == 1 else f"Itens NFe {n}"
            parte.to_excel(xw, sheet_name=aba, index=False)
            ws = xw.sheets[aba]
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, len(parte), len(df.columns) - 1)
            amostra = parte.head(500)
            for idx, col in enumerate(df.columns):
                fmt = f_txt if col in COLUNAS_TEXTO else f_qtd if col == "quantidade" \
                    else f_val if col == "valor_total_item" else None
                larg = min(max(len(col), int(amostra[col].astype(str).str.len().max() or 0)) + 2, 50)
                ws.set_column(idx, idx, larg, fmt)
    return buf.getvalue()


def para_csv(df: pd.DataFrame) -> bytes:
    """CSV para Excel pt-BR: UTF-8 com BOM, separador ';', decimal ','."""
    return df.to_csv(index=False, sep=";", decimal=",", encoding="utf-8-sig").encode("utf-8-sig")


def brl(v: float) -> str:
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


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
    # Arquivos gerados uma única vez (não a cada interação da tela)
    if not df.empty:
        with st.spinner("Gerando Excel e CSV..."):
            st.session_state["xlsx"] = para_excel(df)
            st.session_state["csv"] = para_csv(df)

df = st.session_state.get("df")
if df is not None:
    for a in st.session_state.get("avisos", []):
        st.warning(a)
    if df.empty:
        st.error("Nenhum item de NF-e modelo 55 encontrado nos arquivos enviados.")
    else:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("NF-e", f"{df['chave_acesso'].nunique():,}".replace(",", "."))
        c2.metric("Itens", f"{len(df):,}".replace(",", "."))
        c3.metric("Valor total", brl(df["valor_total_item"].sum()))
        c4.metric("Duplicados removidos", st.session_state.get("removidos", 0))

        # Botões ANTES da tabela: não dependem da renderização dela
        b1, b2, _ = st.columns([1, 1, 3])
        b1.download_button(
            "⬇️ Baixar Excel (.xlsx)", data=st.session_state["xlsx"], file_name="itens_nfe.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary",
        )
        b2.download_button(
            "⬇️ Baixar CSV", data=st.session_state["csv"], file_name="itens_nfe.csv", mime="text/csv",
        )

        if len(df) > LIMITE_PREVIA:
            st.info(f"Prévia das primeiras {LIMITE_PREVIA:,} de {len(df):,} linhas. "
                    "O arquivo para download contém todas.".replace(",", "."))
        st.dataframe(df.head(LIMITE_PREVIA), use_container_width=True, hide_index=True)
