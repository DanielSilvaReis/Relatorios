import pyodbc
import pandas as pd

server = '127.0.0.1'
database = 'cia_hering_prd'
username = 'wise'
password = 'Q?i#~3MS\hD\=sX'
driver = '{ODBC Driver 17 for SQL Server}'

conn_str = f'DRIVER={driver};SERVER={server};DATABASE={database};UID={username};PWD={password}'




try:
    # Testa a conexão (timeout curto para não travar)
    print("🔍 Testando conexão com o banco...")
    conn = pyodbc.connect(conn_str, timeout=5)
    print("✅ Conexão bem-sucedida!\n")

    query = """
    SELECT top 10
  EMPRESA,MARCA,CNPJ,RAZAO_SOCIAL,REPRESENTANTE,EMAIL,
  CASE
    WHEN EMPRESA = 'CIA HERING' THEN 'MM-SHOWROOM'
    WHEN EMPRESA = 'CIA HERING-STK' THEN 'MM-ESTOQUE'
    WHEN EMPRESA = 'CIA HERING-FRQ' THEN 'FRQ-SHOWROOM'
    WHEN EMPRESA = 'CIA HERING-FRQ-STK' THEN 'FRQ-ESTOQUE'
    WHEN EMPRESA = 'CIA HERING-EXP' THEN 'EXP-SHOWROOM'
    WHEN EMPRESA = 'CIA HERING-EXP-STK' THEN 'EXP-ESTOQUE'
    WHEN EMPRESA = 'CIA HERING-EXP-FRQ' THEN 'EXP-FRQ-SHOWROOM'
    WHEN EMPRESA = 'CIA HERING-EXP-FRQ-STK' THEN 'EXP-FRQ-ESTOQUE'
    WHEN EMPRESA = 'CIA HERING-KA' THEN 'KA-SHOWROOM'
    WHEN EMPRESA = 'CIA HERING-KA-STK' THEN 'KA-ESTOQUE'
    ELSE DEPTO END AS DEPTO, TIPO_CLIENTE
 
FROM WS_CLIENTES
WHERE
    EMPRESA NOT LIKE '%bak%' AND
    DT_EXCLUSAO IS NULL AND
    TIPO_CLIENTE <> 'cliente' AND
    MARCA IN ('hering', 'dzarm') AND
    RAZAO_SOCIAL NOT LIKE '%ERICH%' AND
    RAZAO_SOCIAL NOT LIKE '%TESTE%' AND
    RAZAO_SOCIAL NOT LIKE '%SuporteWise%'
    """

print(resultado)


    df = pd.read_sql(query, conn)
    conn.close()

    # Agrupa e exporta
    resultado = (
        df.groupby(['EMPRESA', 'TIPO_LOGIN'])
        .size()
        .reset_index(name='TOTAL')
        .pivot(index='EMPRESA', columns='TIPO_LOGIN', values='TOTAL')
        .fillna(0)
        .astype(int)
    )

    resultado.to_excel('logins_por_empresa.xlsx')
    print("📊 Planilha gerada com sucesso!")

except pyodbc.OperationalError as e:
    print("❌ Não foi possível conectar ao banco. Verifique se está na rede/proxy correto.")
    print("Detalhes técnicos:", e)
except Exception as e:
    print("⚠️ Ocorreu um erro inesperado:", e)
