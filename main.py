
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList

def collect_data(file_path):
    """Coleta dados de um arquivo CSV."""
    try:
        df = pd.read_csv(file_path)
        print(f"Dados coletados com sucesso de {file_path}")
        return df
    except FileNotFoundError:
        print(f"Erro: Arquivo {file_path} não encontrado.")
        return None
    except Exception as e:
        print(f"Erro ao coletar dados: {e}")
        return None

def process_data(df):
    """Processa os dados (ex: calcula uma nova coluna)."""
    if df is not None:
        try:
            df["Total"] = df["Quantidade"] * df["Preco_Unitario"]
            print("Dados processados: coluna 'Total' adicionada.")
        except KeyError as e:
            print(f"Erro ao processar dados: Coluna ausente - {e}")
        except Exception as e:
            print(f"Erro inesperado ao processar dados: {e}")
    return df

def format_data(df):
    """Formata os dados para o Excel (ex: renomeia colunas)."""
    if df is not None:
        try:
            df.rename(columns={'Produto': 'Item', 'Quantidade': 'Qtd', 'Preco_Unitario': 'Preço Unit.'}, inplace=True)
            print("Dados formatados: colunas renomeadas.")
        except Exception as e:
            print(f"Erro ao formatar dados: {e}")
    return df

def filter_columns(df, columns_to_keep):
    """Filtra as colunas do DataFrame."""
    if df is not None and columns_to_keep:
        try:
            df = df[columns_to_keep]
            print(f"Colunas filtradas: {columns_to_keep}")
        except KeyError as e:
            print(f"Erro ao filtrar colunas: Coluna ausente - {e}")
        except Exception as e:
            print(f"Erro inesperado ao filtrar colunas: {e}")
    return df

def add_chart_to_excel(output_path, sheet_name='Sheet1', chart_title='Vendas por Item', x_axis_title='Item', y_axis_title='Total'):
    """Adiciona um gráfico de barras ao arquivo Excel existente."""
    try:
        wb = load_workbook(output_path)
        ws = wb[sheet_name]

        # Encontrar o índice da coluna pelo nome
        header = [cell.value for cell in ws[1]]
        try:
            total_col_idx = header.index('Total') + 1  # +1 porque openpyxl é 1-based
            item_col_idx = header.index('Item') + 1
        except ValueError as e:
            print(f"Erro: Coluna não encontrada no cabeçalho da planilha - {e}")
            return

        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = chart_title
        chart.y_axis.title = y_axis_title
        chart.x_axis.title = x_axis_title

        data = Reference(ws, min_col=total_col_idx, min_row=1, max_row=ws.max_row, max_col=total_col_idx)
        categories = Reference(ws, min_col=item_col_idx, min_row=2, max_row=ws.max_row)

        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)

        # Adicionar rótulos de dados
        chart.dLbls = DataLabelList()
        chart.dLbls.showVal = True

        ws.add_chart(chart, "E2") # Posição do gráfico na planilha

        wb.save(output_path)
        print(f"Gráfico adicionado com sucesso ao arquivo {output_path}")
    except FileNotFoundError:
        print(f"Erro: Arquivo {output_path} não encontrado para adicionar o gráfico.")
    except KeyError as e:
        print(f"Erro ao adicionar gráfico: Planilha ou coluna não encontrada - {e}")
    except Exception as e:
        print(f"Erro inesperado ao adicionar gráfico: {e}")

def export_to_excel(df, output_path):
    """Exporta os dados processados para um arquivo Excel."""
    if df is not None:
        try:
            df.to_excel(output_path, index=False)
            print(f"Relatório exportado com sucesso para {output_path}")
        except Exception as e:
            print(f"Erro ao exportar para Excel: {e}")

if __name__ == "__main__":
    # Exemplo de uso
    input_csv = 'data.csv'
    output_excel = 'relatorio_vendas.xlsx'

    # Criar um arquivo CSV de exemplo para teste
    sample_data = {
        'Produto': ['Caneta', 'Caderno', 'Borracha', 'Lápis'],
        'Quantidade': [10, 5, 20, 15],
        'Preco_Unitario': [2.50, 15.00, 1.20, 0.80]
    }
    sample_df = pd.DataFrame(sample_data)
    sample_df.to_csv(input_csv, index=False)
    print(f"Arquivo de exemplo '{input_csv}' criado.")

    df = collect_data(input_csv)
    df = process_data(df)
    df = format_data(df)

    # Exemplo de uso da nova funcionalidade de filtro de colunas
    df = filter_columns(df, ['Item', 'Qtd', 'Preço Unit.', 'Total'])

    export_to_excel(df, output_excel)
    add_chart_to_excel(output_excel)


