import io

import pandas as pd
import streamlit as st

# ============================================================
# PARÂMETROS DO CÁLCULO (ajuste aqui)
# ============================================================
TETO = 46366.19
LIMITE = 0.30

RUBRICAS = {
    "Subsidio": [101400],
    "Substituicao": [101460, 115020, 115040, 115050],
    "VPNI": [101410],
    "ATS": [102410, 102420, 202410, 204210],
    "AbonoPermanencia": [115550],
}

COLUNAS_OBRIGATORIAS = ["Matricula", "CdRubrica", "ValorDec"]


# ============================================================
# FUNÇÕES DE CÁLCULO
# ============================================================
def preparar_folha(df):
    """Padroniza as colunas usadas no cálculo."""
    df = df.copy()
    df["Matricula"] = pd.to_numeric(df["Matricula"], errors="coerce").astype("Int64")
    df["CdRubrica"] = pd.to_numeric(df["CdRubrica"], errors="coerce").astype("Int64")
    df["ValorDec"] = pd.to_numeric(df["ValorDec"], errors="coerce").fillna(0)
    return df


def soma_rubricas(folha, matricula, rubricas):
    """Soma as rubricas informadas para a matrícula (0 se não houver)."""
    filtro = (folha["Matricula"] == matricula) & (folha["CdRubrica"].isin(rubricas))
    return float(folha.loc[filtro, "ValorDec"].sum())


def dias_que_cabem(valor_dia, dias_restantes, limite30):
    """Soma o abono dia a dia e para no dia que ultrapassaria o limite."""
    acumulado = 0.0
    dias_lancados = 0

    for dia in range(1, dias_restantes + 1):
        if round(acumulado + valor_dia, 2) > limite30:
            break
        acumulado += valor_dia
        dias_lancados = dia

    return dias_lancados, round(acumulado, 2)


def calcular_abono(folha, matricula, dias_vendidos, dias_ja_pagos=0):
    vlrSubsidio = soma_rubricas(folha, matricula, RUBRICAS["Subsidio"])
    vlrSubstituicao = soma_rubricas(folha, matricula, RUBRICAS["Substituicao"])
    vlrVpni = soma_rubricas(folha, matricula, RUBRICAS["VPNI"])
    vlrAts = soma_rubricas(folha, matricula, RUBRICAS["ATS"])
    vlrAbonoPermanencia = soma_rubricas(folha, matricula, RUBRICAS["AbonoPermanencia"])

    total = vlrSubsidio + vlrAts + vlrSubstituicao + vlrVpni
    baseLimitadaAoTeto = min(total, TETO)

    reflexoNat = total / 12
    baseAbono = total + vlrAbonoPermanencia + reflexoNat

    # Abono proporcional aos dias vendidos (10 dias = baseAbono / 3)
    abonoPecuniario = baseAbono / 30 * dias_vendidos
    tercoAbono = abonoPecuniario / 3
    totalAbonoPecuniario = abonoPecuniario + tercoAbono

    valorDia = totalAbonoPecuniario / dias_vendidos

    limite30 = round((vlrSubsidio + vlrSubstituicao) * LIMITE, 2)

    dias_restantes = dias_vendidos - dias_ja_pagos
    diasLancar, valorLancar = dias_que_cabem(valorDia, dias_restantes, limite30)

    return {
        "Matricula": matricula,
        "Subsidio": vlrSubsidio,
        "Substituicao": vlrSubstituicao,
        "VPNI": vlrVpni,
        "ATS": vlrAts,
        "AbonoPermanencia": vlrAbonoPermanencia,
        "Total": round(total, 2),
        "BaseLimitadaAoTeto": round(baseLimitadaAoTeto, 2),
        "ReflexoNatalina": round(reflexoNat, 2),
        "BaseAbono": round(baseAbono, 2),
        "AbonoPecuniario": round(abonoPecuniario, 2),
        "TercoAbono": round(tercoAbono, 2),
        "TotalAbonoPecuniario": round(totalAbonoPecuniario, 2),
        "DiasVendidos": dias_vendidos,
        "DiasJaPagos": dias_ja_pagos,
        "ValorDia": round(valorDia, 2),
        "Limite30": limite30,
        "DiasLancar": diasLancar,
        "ValorLancar": valorLancar,
        "DiasSaldo": dias_restantes - diasLancar,
    }


def reais(valor):
    """Formata número como R$ 1.234,56."""
    texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def gerar_excel(dados):
    buffer = io.BytesIO()
    pd.DataFrame([dados]).to_excel(buffer, index=False)
    return buffer.getvalue()


# ============================================================
# TELA
# ============================================================
st.set_page_config(page_title="Abono Pecuniário", page_icon="📄", layout="centered")
st.title("Cálculo do Abono Pecuniário")
st.caption("Magistrados • limite de 30% da folha por mês")

# ---- 1. Planilha da folha ----
st.subheader("1. Folha de pagamento")
arquivo = st.file_uploader("Carregue a planilha da folha (.xlsx)", type=["xlsx"])

if arquivo is None:
    st.info("Carregue a planilha para começar.")
    st.stop()

abas = pd.ExcelFile(arquivo).sheet_names
aba = st.selectbox("Aba da planilha", abas)

folha = pd.read_excel(arquivo, sheet_name=aba)

faltando = [c for c in COLUNAS_OBRIGATORIAS if c not in folha.columns]
if faltando:
    st.error(
        f"A aba '{aba}' não tem as colunas: {', '.join(faltando)}. "
        f"Colunas encontradas: {', '.join(map(str, folha.columns))}"
    )
    st.stop()

folha = preparar_folha(folha)
st.success(f"Folha carregada: {len(folha)} linhas, {folha['Matricula'].nunique()} matrículas.")

# ---- 2. Dados do abono ----
st.subheader("2. Dados do abono")

with st.form("dados_abono"):
    matricula = st.number_input("Matrícula do magistrado", min_value=0, step=1, format="%d")
    col1, col2 = st.columns(2)
    dias_vendidos = col1.radio("Dias vendidos", [10, 30], horizontal=True)
    dias_ja_pagos = col2.number_input(
        "Dias já pagos em meses anteriores", min_value=0, max_value=30, step=1
    )
    calcular = st.form_submit_button("Calcular", type="primary")

if not calcular:
    st.stop()

if matricula not in set(folha["Matricula"].dropna()):
    st.error(f"Matrícula {matricula} não encontrada na folha carregada.")
    st.stop()

if dias_ja_pagos >= dias_vendidos:
    st.warning("Todos os dias vendidos já foram pagos. Não há saldo a lançar.")
    st.stop()

r = calcular_abono(folha, int(matricula), int(dias_vendidos), int(dias_ja_pagos))

# ---- 3. Resultado ----
st.subheader("3. Resultado")

c1, c2, c3 = st.columns(3)
c1.metric("Valor a lançar", reais(r["ValorLancar"]))
c2.metric("Dias a lançar", f"{r['DiasLancar']} de {dias_vendidos - dias_ja_pagos}")
c3.metric("Dias de saldo", r["DiasSaldo"])

if r["DiasLancar"] == 0:
    st.warning("Nem 1 dia de abono cabe no limite de 30% desta folha.")
elif r["DiasSaldo"] > 0:
    st.info(f"Ficam {r['DiasSaldo']} dia(s) para o mês seguinte.")
else:
    st.success("O abono cabe inteiro no limite deste mês.")

with st.expander("Ver detalhamento do cálculo", expanded=True):
    linhas = [
        ("Subsídio", reais(r["Subsidio"])),
        ("Substituição", reais(r["Substituicao"])),
        ("VPNI", reais(r["VPNI"])),
        ("ATS", reais(r["ATS"])),
        ("Total da remuneração", reais(r["Total"])),
        ("Base limitada ao teto", reais(r["BaseLimitadaAoTeto"])),
        ("Abono de permanência", reais(r["AbonoPermanencia"])),
        ("Reflexo natalina (1/12)", reais(r["ReflexoNatalina"])),
        ("Base do abono", reais(r["BaseAbono"])),
        (f"Abono pecuniário ({dias_vendidos} dias)", reais(r["AbonoPecuniario"])),
        ("1/3 sobre o abono", reais(r["TercoAbono"])),
        ("Total do abono pecuniário", reais(r["TotalAbonoPecuniario"])),
        ("Valor de 1 dia", reais(r["ValorDia"])),
        ("Limite de 30% (subsídio + substituição)", reais(r["Limite30"])),
        ("Valor a lançar neste mês", reais(r["ValorLancar"])),
    ]
    st.table(pd.DataFrame(linhas, columns=["Item", "Valor"]).set_index("Item"))

st.download_button(
    "Baixar resultado em Excel",
    data=gerar_excel(r),
    file_name=f"abono_{int(matricula)}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
