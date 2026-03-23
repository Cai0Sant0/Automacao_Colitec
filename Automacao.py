import pandas as pd
import os
import glob
from sqlalchemy import create_engine, text
import configparser
from openpyxl.styles import Font, Alignment

# ── Configurações de Pastas ───────────────────────────────────────────────────
PASTA_ENTRADA = r"C:\Users\caio.barbosa\Desktop\AutomacaoGithub\Entrada"
PASTA_SAIDA   = r"C:\Users\caio.barbosa\Desktop\AutomacaoGithub\Saida"

config = configparser.ConfigParser()
config.read(r"C:\Users\caio.barbosa\Desktop\AutomacaoGithub\config.ini")

db = config['database']

os.makedirs(PASTA_ENTRADA, exist_ok=True)
os.makedirs(PASTA_SAIDA,   exist_ok=True)

# ── Conexão SQL Server ────────────────────────────────────────────────────────
ENGINE = create_engine(
    f"mssql+pyodbc://{db['user']}:{db['password']}@{db['host']}/{db['name']}"
    "?driver=ODBC+Driver+17+for+SQL+Server"
)

def buscar_nomes_produtos(codigos: list) -> pd.DataFrame:
    # Busca nomes no banco tratando campos CHAR e removendo duplicatas de SQL
    if not codigos:
        return pd.DataFrame(columns=['CODIGO_PRODUTO', 'NmProduto'])

    placeholders = ", ".join(f"'{str(c)}'" for c in codigos)

    query = text(f"""
        SELECT 
            RTRIM(CAST(CdChamada AS VARCHAR)) as CODIGO_PRODUTO, 
            NmProduto
        FROM vw_rm_estoques
        WHERE CdChamada IN ({placeholders})
    """)

    with ENGINE.connect() as conn:
        df_nomes = pd.read_sql(query, conn)

    df_nomes['CODIGO_PRODUTO'] = df_nomes['CODIGO_PRODUTO'].astype(str).str.strip()
    df_nomes = df_nomes.drop_duplicates(subset=['CODIGO_PRODUTO'], keep='first')
    
    return df_nomes

# ── Processamento Principal ───────────────────────────────────────────────────
def processar_dados():
    arquivos = glob.glob(os.path.join(PASTA_ENTRADA, "*.txt"))

    if not arquivos:
        print(f"Aguardando arquivos em: {PASTA_ENTRADA}")
        return

    for caminho in arquivos:
        nome_arquivo = os.path.basename(caminho)
        print(f"\n>>> Processando: {nome_arquivo}")

        dados_lista = []
        with open(caminho, 'r', encoding='utf-8') as f:
            for linha in f:
                if ';' in linha:
                    partes = linha.split(';')
                    barra  = partes[0].strip()
                    
                    try:
                        codigo   = barra[1:7].strip()
                        peso_raw = barra[7:12]
                        valor_quant = int(peso_raw) / 1000
                        dados_lista.append({'CODIGO_PRODUTO': codigo, 'QUANT_TOTAL': valor_quant})
                    except (ValueError, IndexError):
                        continue

        if not dados_lista:
            print(f"! Arquivo vazio ou inválido: {nome_arquivo}")
            continue

        # 1. Agrupar e Somar
        df = pd.DataFrame(dados_lista)
        df_final = df.groupby('CODIGO_PRODUTO', as_index=False)['QUANT_TOTAL'].sum()
        
        # 2. Buscar Nomes no SQL
        try:
            codigos_unicos = df_final['CODIGO_PRODUTO'].unique().tolist()
            df_nomes = buscar_nomes_produtos(codigos_unicos)
            
            df_final = df_final.merge(df_nomes, on='CODIGO_PRODUTO', how='left')
            df_final['NmProduto'] = df_final['NmProduto'].fillna('NÃO ENCONTRADO NO ERP')
            df_final = df_final.groupby(['CODIGO_PRODUTO', 'NmProduto'], as_index=False)['QUANT_TOTAL'].sum()
            
        except Exception as e:
            print(f"⚠️ Erro ao consultar banco: {e}")
            df_final['NmProduto'] = 'ERRO DE CONEXÃO'

        # 3. Formatação
        df_final = df_final[['CODIGO_PRODUTO', 'NmProduto', 'QUANT_TOTAL']]
        df_final.columns = ['Código', 'Nome Produto', 'Quant Total']
        df_final['Quant Total'] = df_final['Quant Total'].round(2)

        nome_excel    = nome_arquivo.replace(".txt", ".xlsx")
        caminho_excel = os.path.join(PASTA_SAIDA, nome_excel)
        
        # 4. Exportar Excel com título ─────────────────────────────────────────
        try:
            nome_aba = "Inventário"
            titulo   = nome_arquivo.replace(".txt", "")

            with pd.ExcelWriter(caminho_excel, engine='openpyxl') as writer:
                df_final.to_excel(writer, index=False, sheet_name=nome_aba, startrow=2)

                ws = writer.sheets[nome_aba]
                ws['A1'] = titulo
                ws['A1'].font = Font(bold=True, size=24)
                ws.merge_cells('A1:C1')
                ws['A1'].alignment = Alignment(horizontal='center', vertical='center')

                ws.column_dimensions['A'].width = 10
                ws.column_dimensions['B'].width = 65
                ws.column_dimensions['C'].width = 10

            print(f"✅ Planilha criada: {nome_excel}")
            os.remove(caminho)
            print(f"🗑️  Arquivo TXT removido.")

            try:
                os.startfile(caminho_excel,'print')
                print(f"🖨️  Enviando '{nome_excel}' para impressão...")
            except Exception as e:
                print(f"⚠️ Erro ao enviar para impressão: {e}")

        except PermissionError:
            print(f"❌ ERRO: O arquivo '{nome_excel}' está aberto. Feche-o para continuar.")
        except Exception as e:
            print(f"❌ Erro ao salvar: {e}")

if __name__ == "__main__":
    try:
        processar_dados()
    except Exception as e:
        print(f"\nERRO CRÍTICO: {e}")
    input("\nProcesso finalizado. Pressione Enter para fechar...")