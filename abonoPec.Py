import pandas as pd
import sqlite3

# ============================================================
# PARÂMETROS (ajuste aqui)
# ============================================================
ARQUIVO_EXCEL = "dados/1479_Magistrados.xlsx"
ABA = "1479"
ARQUIVO_DB = "dados/1479_Magistrados.db"

TETO = 46366.19
LIMITE = 0.30

MATRICULA = 320175
DIAS_VENDIDOS = 10      # 10 ou 30
DIAS_JA_PAGOS = 0       # dias de abono já lançados em meses anteriores

RUBRICAS_SUBSIDIO = [101400]
RUBRICAS_SUBSTITUICAO = [101460, 115020, 115040, 115050]
RUBRICAS_VPNI = [101410]
RUBRICAS_ATS = [102410, 102420, 202410, 204210]
RUBRICAS_ABONO_PERMANENCIA = [115550]


# ============================================================
# CARGA DA FOLHA NO BANCO
# ============================================================
df = pd.read_excel(ARQUIVO_EXCEL, sheet_name=ABA)
conn = sqlite3.connect(ARQUIVO_DB)
df.to_sql("f1479", conn, if_exists="replace", index=False)


# ============================================================
# FUNÇÕES
# ============================================================
def soma_rubricas(matricula, rubricas):
    """Soma as rubricas informadas para a matrícula (0 se não houver)."""
    marcadores = ", ".join("?" * len(rubricas))
    resultado = pd.read_sql(
        f""" SELECT COALESCE(SUM(ValorDec), 0) AS valor
             FROM f1479
             WHERE Matricula = ? AND CdRubrica IN ({marcadores})
        """,
        conn,
        params=(matricula, *rubricas),
    )
    return float(resultado["valor"].iloc[0])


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


def calcular_abono(matricula, dias_vendidos, dias_ja_pagos=0):
    vlrSubsidio = soma_rubricas(matricula, RUBRICAS_SUBSIDIO)
    vlrSubstituicao = soma_rubricas(matricula, RUBRICAS_SUBSTITUICAO)
    vlrVpni = soma_rubricas(matricula, RUBRICAS_VPNI)
    vlrAts = soma_rubricas(matricula, RUBRICAS_ATS)
    vlrAbonoPermanencia = soma_rubricas(matricula, RUBRICAS_ABONO_PERMANENCIA)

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


# ============================================================
# EXECUÇÃO
# ============================================================
resultado = calcular_abono(MATRICULA, DIAS_VENDIDOS, DIAS_JA_PAGOS)

for campo, valor in resultado.items():
    print(f"{campo:22}: {valor}")

pd.DataFrame([resultado]).to_excel(f"dados/abono_{MATRICULA}.xlsx", index=False)

conn.close()