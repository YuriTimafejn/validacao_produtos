import pandas as pd
import os
from dotenv import load_dotenv
from sqlalchemy import create_engine
from sqlalchemy.engine import URL

def adicionar_produtos_excel():
    # Configurações
    arquivo_excel = './data.xlsx'
    sheet_name = 'Export'

    # Carregar variáveis de ambiente do arquivo .env
    load_dotenv()

    # Obter credenciais do banco de dados a partir das variáveis de ambiente
    db_username = os.getenv("DB_USERNAME")
    db_password = os.getenv("DB_PASSWORD")
    db_host = os.getenv("DB_HOST")
    db_port = os.getenv("DB_PORT")
    db_database = os.getenv("DB_DATABASE")

    if not all([db_username, db_password, db_host, db_port, db_database]):
        print("Erro: As variáveis de ambiente do banco de dados não foram definidas. Verifique seu arquivo .env.")
        return

    connection_url = URL.create(
        drivername="mssql+pyodbc",
        username=db_username,
        password=db_password,
        host=db_host,
        port=int(db_port),
        database=db_database,
        query={
            "driver": "ODBC Driver 17 for SQL Server",
            "TrustServerCertificate": "yes",
        },
    )
    
    # 1. Ler Excel
    print("Lendo arquivo Excel...")
    df = pd.read_excel(arquivo_excel, sheet_name=sheet_name)
    
    # 2. Conectar ao banco
    print("Conectando ao banco de dados...")
    try:
        engine = create_engine(connection_url)
        # Testar conexão
        with engine.connect() as conn:
            print("Conexão estabelecida com sucesso.")
    except Exception as e:
        print(f"Erro ao conectar ao banco: {e}")
        return
    
    # 3. Processamento individual por linha do Excel
    novos_registros = []
    total_rows = len(df)
    print(f"Iniciando processamento individual de {total_rows} linhas do Excel...")

    # Iterar sobre cada linha do DataFrame original
    for index, row in df.iterrows():
        print(f"Processando linha {index + 1}/{total_rows}...")
        lote = row['Lote']
        qtd = row['Quantidade']

        # Query para buscar produto, local e saldo, usando apenas a tabela SB8010 e filtrando por lote
        query = f"""
        SELECT B8_PRODUTO as produto, B8_LOCAL as armazem, B8_SALDO as saldo_local
        FROM SB8010
        WHERE B8_LOTECTL = '{str(lote)}'
        AND D_E_L_E_T_ = ' '
        """

        try:
            resultado_db = pd.read_sql(query, engine)

            if resultado_db.empty:
                # Se não encontrar, mantém a linha original com colunas extras vazias
                novo_registro = row.to_dict()
                novo_registro['Produto'] = 'NÃO ENCONTRADO'
                novo_registro['Armazem'] = 'N/A'
                novo_registro['Saldo_Local'] = 'N/A'
                novo_registro['SQL_Gerado'] = query
                novos_registros.append(novo_registro)
            else:
                # Se encontrar, duplica a linha para cada local encontrado
                for _, db_row in resultado_db.iterrows():
                    novo_registro = row.to_dict()
                    novo_registro['Produto'] = db_row['produto']
                    novo_registro['Armazem'] = db_row['armazem']
                    novo_registro['Saldo_Local'] = db_row['saldo_local']
                    novo_registro['SQL_Gerado'] = query
                    novos_registros.append(novo_registro)

        except Exception as e:
            print(f"Erro ao processar linha {index + 1} ({lote}, {qtd}): {e}")
            # Em caso de erro, adiciona a linha original com status de erro
            novo_registro = row.to_dict()
            novo_registro['Produto'] = 'ERRO NA CONSULTA'
            novo_registro['Armazem'] = 'ERRO'
            novo_registro['Saldo_Local'] = 'ERRO'
            novo_registro['SQL_Gerado'] = query
            novos_registros.append(novo_registro)

    # 4. Criar DataFrame final a partir dos registros coletados
    df_final = pd.DataFrame(novos_registros)
    
    # 5. Salvar resultado
    novo_arquivo = 'data_com_produto_e_local.xlsx'
    df_final.to_excel(novo_arquivo, index=False)
    print(f"Arquivo salvo como: {novo_arquivo}")
    print(f"Total de linhas no resultado: {len(df_final)}")
    
    return df_final

# Executar
if __name__ == "__main__":
    df_resultado = adicionar_produtos_excel()