import streamlit as st
import pandas as pd
from pathlib import Path
import openpyxl

st.set_page_config(page_title="App de Calibração (milivolts)", layout="wide")

st.title("App de Calibração (milivolts) — baseado na sua planilha")

st.markdown("""
Este app lê a planilha **milivolts.xlsx**, permite **editar** os campos e **salvar de volta** no Excel.

- **Editável:** Sensor, MV inicial, Fator, MV Calibrado  
- **Calculado automaticamente:** MV Final (= MV inicial * Fator) e Diferença (= MV Final - MV Calibrado)
""")

DEFAULT_FILE = Path("milivolts.xlsx")

def load_workbook_table(xlsx_path: Path) -> pd.DataFrame:
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws = wb.active

    rows = list(ws.iter_rows(min_row=2, values_only=True))
    data = []
    for r in rows:
        if r is None or all(v is None for v in r):
            continue
        sensor = r[0]
        mv_inicial = r[1]
        fator = r[2]
        mv_cal = r[4]
        data.append([sensor, mv_inicial, fator, mv_cal])

    df = pd.DataFrame(data, columns=["Sensor", "MV inicial", "Fator", "MV Calibrado"])
    for col in ["MV inicial", "Fator", "MV Calibrado"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["Sensor"] = df["Sensor"].astype("string")
    return df

def compute(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["MV Final"] = out["MV inicial"] * out["Fator"]
    out["Diferença"] = out["MV Final"] - out["MV Calibrado"]
    return out

def save_to_excel(df_base: pd.DataFrame, xlsx_in: Path, xlsx_out: Path):
    wb = openpyxl.load_workbook(xlsx_in)
    ws = wb.active

    # Limpa tudo
    ws.delete_rows(1, ws.max_row)

    # Cabeçalho (mantém o padrão do seu arquivo)
    headers = [None, "MV inicial", "Fator", "MV Final", "MV Calibrado", "Diferença"]
    ws.append(headers)

    for i, row in df_base.reset_index(drop=True).iterrows():
        excel_row = i + 2  # começa na linha 2
        sensor = row.get("Sensor")
        mv_inicial = row.get("MV inicial")
        fator = row.get("Fator")
        mv_cal = row.get("MV Calibrado")

        ws.cell(excel_row, 1, sensor)
        ws.cell(excel_row, 2, None if pd.isna(mv_inicial) else float(mv_inicial))
        ws.cell(excel_row, 3, None if pd.isna(fator) else float(fator))
        ws.cell(excel_row, 4, f"=B{excel_row}*C{excel_row}")  # MV Final
        ws.cell(excel_row, 5, None if pd.isna(mv_cal) else float(mv_cal))
        ws.cell(excel_row, 6, f"=D{excel_row}-E{excel_row}")  # Diferença

    # Ajuste de largura
    widths = [18, 12, 10, 12, 14, 12]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

    wb.save(xlsx_out)

st.sidebar.header("Arquivo")
uploaded = st.sidebar.file_uploader("Envie um Excel (.xlsx) ou use o padrão", type=["xlsx"])
if uploaded is not None:
    tmp_path = Path("uploaded.xlsx")
    tmp_path.write_bytes(uploaded.getbuffer())
    xlsx_path = tmp_path
else:
    xlsx_path = DEFAULT_FILE

if not xlsx_path.exists():
    st.error("Arquivo milivolts.xlsx não encontrado. Coloque-o na mesma pasta do app ou envie pela lateral.")
    st.stop()

df = load_workbook_table(xlsx_path)

if "df_edit" not in st.session_state:
    st.session_state.df_edit = df.copy()

colA, colB = st.columns([3,2])

with colA:
    st.subheader("Dados (editável)")
    st.caption("Edite as células abaixo. Você pode adicionar/remover linhas.")
    edited = st.data_editor(
        st.session_state.df_edit,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Sensor": st.column_config.TextColumn(required=True),
            "MV inicial": st.column_config.NumberColumn(format="%.4f"),
            "Fator": st.column_config.NumberColumn(format="%.4f"),
            "MV Calibrado": st.column_config.NumberColumn(format="%.4f"),
        }
    )
    st.session_state.df_edit = edited

with colB:
    st.subheader("Ações")
    st.write("Os cálculos atualizam automaticamente na tabela de resultados.")

    st.divider()
    st.write("Salvar gera um novo Excel com fórmulas para MV Final e Diferença.")
    out_name = st.text_input("Nome do arquivo de saída", value="milivolts_app_salvo.xlsx")
    if st.button("Salvar no Excel", type="primary", use_container_width=True):
        out_path = Path(out_name)
        save_to_excel(st.session_state.df_edit, xlsx_path, out_path)
        st.success("Arquivo salvo!")
        with open(out_path, "rb") as f:
            st.download_button("Baixar Excel salvo", f, file_name=out_path.name, use_container_width=True)

st.subheader("Resultados (calculado)")
df_calc = compute(st.session_state.df_edit)
st.dataframe(df_calc[["Sensor","MV inicial","Fator","MV Final","MV Calibrado","Diferença"]], use_container_width=True)

csv = df_calc.to_csv(index=False).encode("utf-8")
st.download_button("Baixar CSV (resultados)", data=csv, file_name="resultados.csv")
