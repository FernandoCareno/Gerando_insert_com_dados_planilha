import pandas as pd
from datetime import datetime
import os

# =====================================================
# CONFIGURAÇÕES
# =====================================================
arquivo_excel = r"C:\Fernando\Python\Projeto_gerar_insert\SALDO_DEVEDOR_20260123.xlsx"
aba = "Relatório com rubricas"
tabela = "K_SALDO_DEVEDOR_20260123"

pasta_saida = os.path.dirname(arquivo_excel)
arquivo_saida = os.path.join(pasta_saida, "inserts.sql")

# =====================================================
# VALIDAÇÃO
# =====================================================
if not os.path.exists(arquivo_excel):
    raise FileNotFoundError(f"Arquivo não encontrado: {arquivo_excel}")

# =====================================================
# LER EXCEL
# =====================================================
df = pd.read_excel(arquivo_excel, sheet_name=aba)

# =====================================================
# FUNÇÕES
# =====================================================
def limpar_cpf(cpf):
    if pd.isna(cpf):
        return None
    return ''.join(filter(str.isdigit, str(cpf)))

def formatar_valor(valor, coluna):
    if pd.isna(valor):
        return "NULL"

    coluna = coluna.upper().strip()

    # CPF
    if coluna == "CPF":
        cpf = limpar_cpf(valor)
        return "NULL" if not cpf else f"'{cpf}'"

    # MATRÍCULA (MAT ou MATRICULA)
    if coluna in ("MAT", "MATRICULA"):
        return str(int(float(valor)))

    # Datas
    if isinstance(valor, (datetime, pd.Timestamp)):
        return f"TO_DATE('{valor.strftime('%Y-%m-%d')}', 'YYYY-MM-DD')"

    # Números
    if isinstance(valor, (int, float)):
        return str(valor).replace(",", ".")

    # Texto
    valor = str(valor).strip().replace("'", "''")
    return f"'{valor}'"

# =====================================================
# GERAR INSERTS (1 POR LINHA)
# =====================================================
with open(arquivo_saida, "w", encoding="utf-8") as f:
    for _, linha in df.iterrows():
        valores = [
            formatar_valor(valor, coluna)
            for valor, coluna in zip(linha, df.columns)
        ]

        insert = (
            f"INSERT INTO {tabela} "
            f"(COMPETENCIA, COD_SEG, MATRICULA, NOME, CPF, VALOR, "
            f"COD_RUBRICA, TIPO_COPART, UNIDADE, DATA_ARQUIVO) "
            f"VALUES ({', '.join(valores)});"
        )

        f.write(insert + "\n")

print("✅ Arquivo inserts.sql gerado com sucesso!")
print(f"📂 Local: {arquivo_saida}")
print(f"📊 Total de registros: {len(df)}")
