import pyodbc
import pandas as pd
import os

from dotenv import load_dotenv

load_dotenv()

try:
    print("Testando conexão com o banco...")
    conn = pyodbc.connect(
    "DRIVER={ODBC Driver 17 for SQL Server};"
    f"SERVER={os.getenv('DB_SERVER')};"
    f"DATABASE={os.getenv('DB_NAME')};"
    f"UID={os.getenv('DB_USER')};"
    f"PWD={os.getenv('DB_PASSWORD')};"
    "TrustServerCertificate=yes;"
)
    print("Conexão bem-sucedida!\n")

    
    print(" Executando SELECT...")
    query = """
    SELECT
    LTRIM(RTRIM(s.value)) AS Griffe,
    c.EMPRESA,
    c.MARCA,
    c.CNPJ,
    c.RAZAO_SOCIAL,
    c.REPRESENTANTE,
    c.EMAIL,
    CASE
        WHEN c.EMPRESA = 'CIA HERING' THEN 'MM-SHOWROOM'
        WHEN c.EMPRESA = 'CIA HERING-STK' THEN 'MM-ESTOQUE'
        WHEN c.EMPRESA = 'CIA HERING-FRQ' THEN 'FRQ-SHOWROOM'
        WHEN c.EMPRESA = 'CIA HERING-FRQ-STK' THEN 'FRQ-ESTOQUE'
        WHEN c.EMPRESA = 'CIA HERING-EXP' THEN 'EXP-SHOWROOM'
        WHEN c.EMPRESA = 'CIA HERING-EXP-STK' THEN 'EXP-ESTOQUE'
        WHEN c.EMPRESA = 'CIA HERING-EXP-FRQ' THEN 'EXP-FRQ-SHOWROOM'
        WHEN c.EMPRESA = 'CIA HERING-EXP-FRQ-STK' THEN 'EXP-FRQ-ESTOQUE'
        WHEN c.EMPRESA = 'CIA HERING-KA' THEN 'KA-SHOWROOM'
        WHEN c.EMPRESA = 'CIA HERING-KA-STK' THEN 'KA-ESTOQUE'
        ELSE c.DEPTO
    END AS DEPTO,
    c.TIPO_CLIENTE
FROM WS_CLIENTES c
CROSS APPLY STRING_SPLIT(c.GRIFFE, '/') AS s
WHERE
    c.EMPRESA in ('CIA HERING-FRQ','CIA HERING')
    AND c.DT_EXCLUSAO IS NULL
    AND c.TIPO_CLIENTE <> 'cliente'
    AND c.MARCA = 'hering'
    AND LTRIM(RTRIM(s.value)) = 'HERING TEEN'
    AND c.RAZAO_SOCIAL NOT LIKE '%ERICH%'
    AND c.RAZAO_SOCIAL NOT LIKE '%TESTE%'
    AND c.RAZAO_SOCIAL NOT LIKE '%SuporteWise%'

    """

    df = pd.read_sql(query, conn)
    print(f" Consulta concluída! Registros retornados: {len(df)}")
     
    ordem_depto = [
    'MM-SHOWROOM',
    'MM-ESTOQUE',
    'FRQ-SHOWROOM',
    'FRQ-ESTOQUE',
    'EXP-SHOWROOM',
    'EXP-ESTOQUE',
    'EXP-FRQ-SHOWROOM',
    'EXP-FRQ-ESTOQUE',
    'KA-SHOWROOM',
    'KA-ESTOQUE'
                ]

    df['DEPTO'] = pd.Categorical(
    df['DEPTO'],
    categories=ordem_depto,
    ordered=True
    )

     
    print("\n Amostra dos dados:")
    print(df.head())

    #conn.close()
    #print("\n Conexão fechada.")

    if df.empty:
        print(" Nenhum registro encontrado. Verifique os filtros da consulta.")
    else:
        print("\n Preparando aba 'Dados'...")
        print("\n Gerando resumo por EMPRESA, MARCA e TIPO_CLIENTE...")

        resumo = (
        df.groupby(['EMPRESA', 'MARCA', 'Griffe', 'TIPO_CLIENTE'])['Griffe']
        .size()
        .to_frame('QTD_ITENS')
        .reset_index()
        .pivot_table(
            index=['EMPRESA', 'MARCA', 'Griffe'],
            columns='TIPO_CLIENTE',
            values='QTD_ITENS',
            fill_value=0,
            aggfunc='sum'
     )
        .astype(int)
    )
        colunas_tipo = list(resumo.columns)

        resumo['TOTAL'] = resumo.sum(axis=1)

        #linha_total = resumo[colunas_tipo + ['TOTAL_GRIFFES']].sum()

        resumo.loc[('TOTAL GERAL', '', ''), colunas_tipo + ['TOTAL']] = (
        resumo[colunas_tipo + ['TOTAL']].sum()
    )

        print("\n Resumo gerado com sucesso!")
        print(resumo.tail())

        
        print("\n Gerando arquivo Excel com abas 'Dados' e 'Resumo'...")

        print("\n Executando SELECT da base geral de clientes...")

        query_clientes = """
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
        EMPRESA NOT LIKE '%bak%'
        AND DT_EXCLUSAO IS NULL
        AND TIPO_CLIENTE <> 'cliente'
        AND MARCA IN ('hering', 'dzarm')
        AND RAZAO_SOCIAL NOT LIKE '%ERICH%'
        AND RAZAO_SOCIAL NOT LIKE '%TESTE%'
        AND RAZAO_SOCIAL NOT LIKE '%SuporteWise%'
        """

        df_clientes = pd.read_sql(query_clientes, conn)

        print(f" Consulta clientes concluída! Registros retornados: {len(df_clientes)}")

        print("\n Gerando resumo de clientes (sem griffe)...")

        resumo_cliente = (
        df_clientes
        .groupby(['EMPRESA', 'MARCA', 'TIPO_CLIENTE'])
        .size()
        .to_frame('QTD_ITENS')
        .reset_index()
        .pivot_table(
        index=['EMPRESA', 'MARCA'],
        columns='TIPO_CLIENTE',
        values='QTD_ITENS',
        fill_value=0,
        aggfunc='sum'
        )
        .astype(int)
        )

        colunas_tipo_cliente = list(resumo_cliente.columns)

        resumo_cliente['TOTAL'] = resumo_cliente.sum(axis=1)

        # Total geral
        resumo_cliente.loc[('TOTAL GERAL', ''), colunas_tipo_cliente + ['TOTAL']] = (
        resumo_cliente[colunas_tipo_cliente + ['TOTAL']].sum()
        )

        print("\n Resumo_cliente gerado com sucesso!")

        with pd.ExcelWriter('Resumo_por_Departamento.xlsx', engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Dados')
            resumo.to_excel(writer, sheet_name='Resumo')
            df_clientes.to_excel(writer, index=False, sheet_name='Base_Clientes')
            resumo_cliente.to_excel(writer, sheet_name='Resumo_cliente')


        print("\n Arquivo 'Resumo_por_Departamento.xlsx' criado com sucesso!")

        conn.close()
        print("\n Conexão fechada.")

except pyodbc.OperationalError as e:
    print(" Não foi possível conectar ao banco. Verifique se está na rede/proxy correto.")
    print("Detalhes técnicos:", e)

except Exception as e:
    print(" Ocorreu um erro inesperado:", e)
