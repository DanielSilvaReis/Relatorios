import pyodbc
import pandas as pd

server = '127.0.0.1'
database = 'ciahering_hml'
username = 'wise'
password = 'Q?i#~3MS\hD\=sX'
driver = '{ODBC Driver 17 for SQL Server}'

conn_str = f'DRIVER={driver};SERVER={server};DATABASE={database};UID={username};PWD={password}'

try:
    print("Testando conexão com o banco...")
    conn = pyodbc.connect(conn_str, timeout=5)
    print("Conexão bem-sucedida!\n")

    
    print(" Executando SELECT...")
    query = """
    SELECT
        EMPRESA,
        MARCA,
        CNPJ,
        RAZAO_SOCIAL,
        REPRESENTANTE,
        EMAIL,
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
            ELSE DEPTO 
        END AS DEPTO,
        TIPO_CLIENTE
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

    df = pd.read_sql(query, conn)
    print(f" Consulta concluída! Registros retornados: {len(df)}")

    print("\n Amostra dos dados:")
    print(df.head())

    conn.close()
    print("\n Conexão fechada.")

    if df.empty:
        print(" Nenhum registro encontrado. Verifique os filtros da consulta.")
    else:
        print("\n Preparando aba 'Dados'...")
        print("\n Gerando resumo por EMPRESA, MARCA e TIPO_CLIENTE...")

        resumo = (
            df.groupby(['EMPRESA', 'MARCA', 'TIPO_CLIENTE'])
            .size()
            .reset_index(name='TOTAL')
            .pivot_table(
                index=['EMPRESA', 'MARCA'],
                columns='TIPO_CLIENTE',
                values='TOTAL',
                fill_value=0,
                aggfunc='sum'
            )
            .astype(int)
        )

        resumo.loc[('TOTAL GERAL', ''), :] = resumo.sum(numeric_only=True)

        print("\n Resumo gerado com sucesso!")
        print(resumo.tail())

        
        print("\n Gerando arquivo Excel com abas 'Dados' e 'Resumo'...")

        with pd.ExcelWriter('logins_por_empresa.xlsx', engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Dados')
            resumo.to_excel(writer, sheet_name='Resumo')

        print("\n Arquivo 'logins_por_empresa.xlsx' criado com sucesso!")

except pyodbc.OperationalError as e:
    print(" Não foi possível conectar ao banco. Verifique se está na rede/proxy correto.")
    print("Detalhes técnicos:", e)

except Exception as e:
    print(" Ocorreu um erro inesperado:", e)
