"""
Relatório de Atividades por Membro — Streamlit
Autor: Gustavo
"""
import io
import re
import zipfile

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Relatório de Atividades por Membro", page_icon="📊", layout="wide")

DTYPES = {"Processo MAP nº": str, "Processo Nº": str}
MAPA_NOMES = {"genivaldo melo": "Genivaldo"}
COLS_REG = ["Membro", "Ano", "Periodo", "Nome", "Prefeitura", "Status",
            "Resultado", "Data Conclusao", "Processo MAP nº", "Prazo"]
COLS_PROC = ["Membro", "Ano", "Periodo", "Prefeitura", "Resultado",
             "Processo MAP nº", "Prazo", "Data Conclusao"]
RE_PREF = re.compile(
    r"(?:Prefeitura Municipal de|PM de|Munic[ií]pio de|C[âa]mara Municipal de|CM de|Consórcio[\wÀ-ú\s]*?de)\s+"
    r"([A-ZÀ-Úa-zà-ú][A-ZÀ-Úa-zà-ú\s]+)"
)
INVALIDOS_MUN = {"alta", "média", "media", "baixa", "", "nan"}


# ============================================================
# AUXILIARES
# ============================================================
def _col(df, nome):
    """Retorna a coluna como texto limpo (ou série vazia se não existir)."""
    if nome in df.columns:
        return df[nome].fillna("").astype(str).str.strip()
    return pd.Series("", index=df.index)


def ler_csv(conteudo: bytes, **kw) -> pd.DataFrame:
    df = pd.read_csv(io.BytesIO(conteudo), encoding="utf-8-sig", **kw)
    df.columns = df.columns.str.strip()
    return df


def identificar_tipo(conteudo: bytes) -> str:
    cols = ler_csv(conteudo, nrows=0).columns
    if "Servidor Designado" in cols:
        return "instrucao"
    if "Progresso" in cols:
        return "regularidade"
    return "desconhecido"


def normalizar_nome(s: pd.Series) -> pd.Series:
    s = s.str.split().str.join(" ")
    return s.str.lower().map(MAPA_NOMES).fillna(s.str.title())


def explodir_membros(df, coluna="Membro"):
    df = df.assign(**{coluna: _col(df, coluna).str.split(",")}).explode(coluna)
    df[coluna] = df[coluna].str.strip()
    df = df[df[coluna] != ""].copy()
    df[coluna] = normalizar_nome(df[coluna])
    return df


def extrair_prefeitura(municipio, texto):
    if municipio.lower() not in INVALIDOS_MUN:
        return municipio
    m = RE_PREF.search(texto)
    if m:
        nome = re.split(r"[-,/.;]", m.group(1).strip())[0].strip()
        return nome or None
    return None


def classificar_produto(r):
    if not isinstance(r, str):
        return None
    t = r.upper()
    if "TOC" in t and "TCE" in t:
        return "TOC/TCE"
    for tipo in ("TOC", "TCE", "REEXAME", "DENÚNCIA", "DENUNCIA"):
        if tipo in t:
            return "DENÚNCIA" if tipo == "DENUNCIA" else tipo
    return None


# ============================================================
# PROCESSAMENTO
# ============================================================
def processar_regularidade(conteudo: bytes) -> pd.DataFrame:
    df = explodir_membros(ler_csv(conteudo, dtype=DTYPES))
    nome = _col(df, "Nome")
    df["Periodo"] = nome.str.extract(r"(\d[°º]\s*(?:SEMESTRE|QUADRIMESTRE))", flags=re.I)[0].str.strip()
    df["Ano"] = nome.str.extract(r"(\d{4})")[0]
    df["Status"] = _col(df, "Progresso").str.startswith("10.").map({True: "Concluído", False: "Não Concluído"})
    df["Prefeitura"] = (_col(df, "PREFEITURA") + _col(df, "CÂMARA") + _col(df, "DESCENTRALIZADO")).replace("", None)
    df = df.rename(columns={"Resultado:": "Resultado", "Exame Concluído em:": "Data Conclusao"})
    df["Processo MAP nº"] = _col(df, "Processo MAP nº")
    return df[COLS_REG].assign(Origem="Regularidade")


def processar_instrucao(conteudo: bytes) -> pd.DataFrame:
    df = ler_csv(conteudo, dtype=DTYPES)
    df["Prefeitura"] = [extrair_prefeitura(m, t) for m, t in
                        zip(_col(df, "Município"), _col(df, "Observações do Processo"))]
    df = df.rename(columns={"Servidor Designado": "Membro", "Status": "Resultado",
                            "Processo Nº": "Processo MAP nº", "Data p/ Conclusão": "Prazo",
                            "Conclusão": "Data Conclusao"})
    df = explodir_membros(df)
    datas = pd.to_datetime(_col(df, "Entrada na IRCE"), format="%d/%m/%Y", errors="coerce")
    df["Periodo"] = datas.dt.month.map(lambda m: None if pd.isna(m) else ("1º SEMESTRE" if m <= 6 else "2º SEMESTRE"))
    df["Ano"] = datas.dt.year.astype("Int64").astype(str).replace("<NA>", None)
    df["Processo MAP nº"] = _col(df, "Processo MAP nº")
    return df[COLS_PROC].assign(Origem="Instrução de Processos")


def resumo_concluidos(df, mascara):
    return (df[mascara].groupby(["Membro", "Ano", "Periodo"]).size()
            .reset_index(name="Quantidade Concluída"))


def resumo_produtos(df):
    d = df[df["Status"] == "Concluído"].assign(**{"Tipo Produto": lambda x: x["Resultado"].map(classificar_produto)})
    d = d.dropna(subset=["Tipo Produto"])
    return (d.groupby(["Membro", "Ano", "Periodo", "Tipo Produto"]).size()
            .reset_index(name="Quantidade"))


def aba(nome):
    return re.sub(r"[\\/*\[\]:?]", "-", str(nome))[:31] or "SemNome"


def gerar_excel(df, cols, resumo, extras=None) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for membro, grupo in df.groupby("Membro", sort=True):
            grupo[cols].to_excel(w, sheet_name=aba(membro), index=False)
        resumo.to_excel(w, sheet_name="Resumo", index=False)
        for nome, d in (extras or {}).items():
            d.to_excel(w, sheet_name=aba(nome), index=False)
    return buf.getvalue()


@st.cache_data(show_spinner="Processando arquivos...")
def processar(arquivos: tuple):
    """arquivos = tupla de (nome, bytes). Cacheado: filtros não reprocessam."""
    avisos, por_tipo = [], {}
    for nome, conteudo in arquivos:
        tipo = identificar_tipo(conteudo)
        if tipo == "desconhecido":
            avisos.append(f"'{nome}' não foi reconhecido.")
        elif tipo in por_tipo:
            avisos.append(f"Dois arquivos de {tipo} enviados — considerado '{nome}'.")
        if tipo != "desconhecido":
            por_tipo[tipo] = conteudo

    def seguro(func, chave, cols, rotulo):
        if chave not in por_tipo:
            avisos.append(f"Arquivo de {rotulo} não enviado.")
            return pd.DataFrame(columns=cols)
        try:
            return func(por_tipo[chave])
        except KeyError as e:
            avisos.append(f"{rotulo}: coluna {e} não encontrada.")
        except Exception as e:
            avisos.append(f"{rotulo}: erro inesperado — {e}")
        return pd.DataFrame(columns=cols)

    reg = seguro(processar_regularidade, "regularidade", COLS_REG, "Regularidade")
    proc = seguro(processar_instrucao, "instrucao", COLS_PROC, "Instrução de Processos")

    res_reg = resumo_concluidos(reg, reg["Status"] == "Concluído")
    res_proc = resumo_concluidos(proc, proc["Resultado"].astype(str).str.strip().str.upper() == "CONCLUÍDO")
    res_prod = resumo_produtos(reg) if not reg.empty else pd.DataFrame()

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as z:
        if not reg.empty:
            z.writestr("relatorio_regularidade.xlsx",
                       gerar_excel(reg, COLS_REG, res_reg, {"Produtos Tecnicos": res_prod}))
        if not proc.empty:
            z.writestr("relatorio_processos.xlsx", gerar_excel(proc, COLS_PROC, res_proc))

    return reg, proc, res_reg, res_prod, res_proc, zip_buf.getvalue(), avisos


def filtrar(df, membro, periodo):
    if df.empty:
        return df
    m = df["Membro"] == membro
    if periodo != "Todos os períodos":
        ano, per = periodo.split(" - ", 1)
        m &= (df["Ano"].astype(str) == ano) & (df["Periodo"].astype(str) == per)
    return df[m]


def periodos(*dfs):
    s = set()
    for d in dfs:
        v = d.dropna(subset=["Ano", "Periodo"])
        s |= set(v["Ano"].astype(str) + " - " + v["Periodo"].astype(str))
    return sorted(s)


# ============================================================
# INTERFACE
# ============================================================
st.title("📊 Relatório de Atividades por Membro")
st.caption("Envie os 2 CSVs (Regularidade e Instrução de Processos) em qualquer ordem.")

uploads = st.file_uploader("Arquivos CSV", type="csv", accept_multiple_files=True)
if not uploads:
    st.info("Aguardando arquivos...")
    st.stop()

reg, proc, res_reg, res_prod, res_proc, zip_bytes, avisos = processar(
    tuple((f.name, f.getvalue()) for f in uploads)
)

for a in avisos:
    st.warning(a)

c1, c2, c3, c4 = st.columns(4)
c1.metric("Registros Regularidade", len(reg))
c2.metric("Membros Regularidade", reg["Membro"].nunique())
c3.metric("Registros Instrução", len(proc))
c4.metric("Membros Instrução", proc["Membro"].nunique())

t1, t2, t3, t4 = st.tabs(["✅ Regularidade", "📑 Produtos Técnicos", "📂 Instrução", "👤 Por Membro"])
opts = dict(use_container_width=True, hide_index=True)

with t1:
    st.dataframe(res_reg, **opts)
with t2:
    st.dataframe(res_prod, **opts)
with t3:
    st.dataframe(res_proc, **opts)
with t4:
    membros = sorted(set(reg["Membro"]) | set(proc["Membro"]))
    if membros:
        col_a, col_b = st.columns(2)
        membro = col_a.selectbox("Membro", membros)
        periodo = col_b.selectbox("Período", ["Todos os períodos"] + periodos(reg, proc))
        st.markdown("**Regularidade**")
        st.dataframe(filtrar(reg, membro, periodo)[COLS_REG], **opts)
        st.markdown("**Instrução de Processos**")
        st.dataframe(filtrar(proc, membro, periodo)[COLS_PROC], **opts)

if not reg.empty or not proc.empty:
    st.download_button("⬇️ Baixar relatorios.zip (Excel completos)", zip_bytes,
                       "relatorios.zip", "application/zip")
