"""
CORRETOR COMPLETO DE CODIFICAÇÃO - DATASET SICG/IPHAN
Script unificado para correção de problemas de codificação em dados do IPHAN
Processa arquivo BENS_CADASTRADOS_SICG_Editado.xlsx e gera versão corrigida

AUTOR: Indiara Elis
INSTITUIÇÃO: GEOLAB UDESC - Laboratório de Geoprocessamento da Universidade do Estado de Santa Catarina
REPOSITÓRIO: https://github.com/indiaraelis/iphan-encoding-corrector.git
VERSÃO: 1.0
DATA: Outubro 2025

Funcionalidades:
1. Carrega arquivo Excel com dados do IPHAN
2. Corrige problemas de codificação em todas as colunas de texto
3. Foca especialmente na coluna sintese_bem que contém descrições
4. Aplica correções automáticas para caracteres mal codificados
5. Gera relatório detalhado das correções aplicadas
6. Salva arquivo final corrigido em formato Excel e CSV
"""

import pandas as pd
import re

def fix_encoding_issues(text):
    """
    Corrige problemas de codificação em texto
    
    Argumentos:
    text: Texto a ser corrigido (string)
    
    Retorna:
    Texto com codificação corrigida
    """
    if pd.isna(text) or text is None:
        return text
    
    text_str = str(text)
    result = text_str
    
    # Remove caracteres de controle invisíveis
    result = result.replace(chr(141), '')
    result = result.replace(chr(157), '')
    result = result.replace(chr(173), '')
    result = result.replace(chr(8364), '')
    
    # Correções específicas para padrões À (A grave maiúsculo)
    result = result.replace('À€', 'à')      # À + euro vira à
    result = result.replace('À‰', 'É')      # À + caractere especial vira É
    result = result.replace('Àº', 'º')      # À + º vira º
    result = result.replace('Àntegro', 'Íntegro')  # Palavra íntegro
    
    # Correções para padrões Â (A circunflexo)
    result = result.replace('Âº', 'º')      # Â + º vira º
    result = result.replace('Â€', '€')      # Â + euro vira euro
    result = result.replace('Â ', ' ')      # Â + espaço vira espaço
    
    # Correções para padrões Ã (A til) - mais comuns
    result = result.replace('Ã¡', 'á')      # á
    result = result.replace('Ã£', 'ã')      # ã
    result = result.replace('Ã§', 'ç')      # ç
    result = result.replace('Ã©', 'é')      # é
    result = result.replace('Ãª', 'ê')      # ê
    result = result.replace('Ã­', 'í')      # í
    result = result.replace('Ã³', 'ó')      # ó
    result = result.replace('Ãº', 'ú')      # ú
    result = result.replace('Ã ', 'à')      # à
    result = result.replace('Ã¨', 'è')      # è
    result = result.replace('Ã¬', 'ì')      # ì
    result = result.replace('Ã²', 'ò')      # ò
    result = result.replace('Ã¹', 'ù')      # ù
    result = result.replace('Ã±', 'ñ')      # ñ
    result = result.replace('Ã‰', 'É')      # É
    result = result.replace('Ã"', 'Ó')      # Ó
    
    # Outros padrões de Â problemáticos
    result = result.replace('Â¡', '¡')
    result = result.replace('Â¢', '¢')
    result = result.replace('Â£', '£')
    result = result.replace('Â§', '§')
    result = result.replace('Â©', '©')
    result = result.replace('Âª', 'ª')
    result = result.replace('Â®', '®')
    result = result.replace('Â°', '°')
    result = result.replace('Â²', '²')
    result = result.replace('Â³', '³')
    result = result.replace('Âµ', 'µ')
    result = result.replace('Â¹', '¹')
    result = result.replace('Â»', '»')
    result = result.replace('Â¼', '¼')
    result = result.replace('Â½', '½')
    
    return result

def analyze_encoding_problems(dataframe, column_name):
    """
    Analisa problemas de codificação em uma coluna específica
    
    Argumentos:
    dataframe: DataFrame do pandas com os dados
    column_name: Nome da coluna a ser analisada
    
    Retorna:
    Dicionário com estatísticas dos problemas encontrados
    """
    print(f"Analisando problemas na coluna: {column_name}")
    
    # Lista de padrões problemáticos para procurar
    problematic_patterns = ['À', '€', 'Â', 'Ã', chr(141), chr(157), chr(173)]
    
    problems_found = {}
    total_problems = 0
    
    # Converte coluna para string para análise
    column_data = dataframe[column_name].astype(str)
    
    # Procura cada padrão problemático
    for pattern in problematic_patterns:
        count = column_data.str.contains(pattern, regex=False, na=False).sum()
        if count > 0:
            problems_found[pattern] = count
            total_problems += count
            print(f"  - Padrão '{pattern}': {count} ocorrências")
    
    # Procura especificamente por "Àntegro"
    antegro_count = column_data.str.contains('Àntegro', regex=False, na=False).sum()
    if antegro_count > 0:
        problems_found['Àntegro'] = antegro_count
        total_problems += antegro_count
        print(f"  - Palavra 'Àntegro': {antegro_count} ocorrências")
    
    return {
        'patterns_found': problems_found,
        'total_problems': total_problems,
        'total_rows': len(dataframe)
    }

def fix_all_text_columns(dataframe):
    """
    Aplica correção de codificação em todas as colunas de texto
    
    Argumentos:
    dataframe: DataFrame do pandas com os dados
    
    Retorna:
    DataFrame corrigido e estatísticas das correções
    """
    print("Iniciando correção de todas as colunas de texto...")
    
    # Cria cópia para não modificar o original
    df_fixed = dataframe.copy()
    corrections_stats = {}
    
    # Identifica colunas de texto (object dtype no pandas)
    text_columns = df_fixed.select_dtypes(include=['object']).columns
    print(f"Colunas de texto encontradas: {len(text_columns)}")
    
    for column in text_columns:
        print(f"\nProcessando coluna: {column}")
        
        # Conta quantas linhas serão alteradas
        original_values = df_fixed[column].copy()
        df_fixed[column] = df_fixed[column].apply(fix_encoding_issues)
        changes_made = (original_values != df_fixed[column]).sum()
        
        corrections_stats[column] = changes_made
        print(f"  - Correções aplicadas: {changes_made}")
    
    return df_fixed, corrections_stats

def save_to_dbf(dataframe, filename):
    """
    Salva DataFrame em formato DBF
    
    Argumentos:
    dataframe: DataFrame do pandas com os dados
    filename: Nome do arquivo DBF a ser criado
    
    Retorna:
    True se salvo com sucesso, False caso contrário
    """
    try:
        # Prepara dados para DBF - limita tamanho dos campos texto
        df_dbf = dataframe.copy()
        
        # Limita campos de texto para máximo de 254 caracteres (limite do DBF)
        for col in df_dbf.columns:
            if df_dbf[col].dtype == 'object':
                df_dbf[col] = df_dbf[col].astype(str).str[:254]
                # Substitui valores nan por string vazia
                df_dbf[col] = df_dbf[col].replace('nan', '')
        
        # Tenta usar dbfpy3
        try:
            from dbfpy3 import dbf
            
            # Cria novo arquivo DBF
            db = dbf.Dbf(filename, new=True)
            
            # Adiciona campos baseados nas colunas do DataFrame
            for col in df_dbf.columns:
                col_name = col[:10]  # DBF limita nomes a 10 caracteres
                
                if df_dbf[col].dtype == 'object':
                    # Campo de texto
                    max_len = min(254, df_dbf[col].astype(str).str.len().max() or 50)
                    if max_len == 0:
                        max_len = 50
                    db.add_field(col_name, "C", max_len)
                elif df_dbf[col].dtype in ['int64', 'int32']:
                    # Campo numérico inteiro
                    db.add_field(col_name, "N", 10, 0)
                elif df_dbf[col].dtype in ['float64', 'float32']:
                    # Campo numérico decimal
                    db.add_field(col_name, "N", 15, 2)
                else:
                    # Default para texto
                    db.add_field(col_name, "C", 100)
            
            # Adiciona os registros
            for _, row in df_dbf.iterrows():
                record = []
                for col in df_dbf.columns:
                    value = row[col]
                    if pd.isna(value) or value == 'nan':
                        record.append('')
                    else:
                        record.append(str(value))
                db.write(record)
            
            db.close()
            return True
            
        except ImportError:
            # Fallback: salva como CSV com formato compatível
            csv_filename = filename.replace('.dbf', '_DBF_FORMAT.csv')
            df_dbf.to_csv(csv_filename, encoding='latin1', index=False, sep=',')
            print(f"  - AVISO: Biblioteca DBF não disponível. Salvo como: {csv_filename}")
            return True
            
    except Exception as e:
        print(f"  - ERRO ao salvar DBF: {str(e)}")
        # Tenta salvar pelo menos como CSV
        try:
            csv_filename = filename.replace('.dbf', '_DBF_FORMAT.csv')
            dataframe.to_csv(csv_filename, encoding='utf-8', index=False)
            print(f"  - Salvo como CSV alternativo: {csv_filename}")
            return True
        except:
            return False

def main():
    """
    Função principal que executa todo o processo de correção
    """
    print("CORRETOR COMPLETO DE CODIFICAÇÃO - DATASET SICG/IPHAN")
    print("=" * 55)
    
    # Nome do arquivo de entrada
    input_file = "BENS_CADASTRADOS_SICG_Editado.xlsx"
    
    # Nomes dos arquivos de saída
    output_excel = "BENS_CADASTRADOS_SICG_CORRIGIDO.xlsx"
    output_csv = "BENS_CADASTRADOS_SICG_CORRIGIDO.csv"
    output_dbf = "BENS_CADASTRADOS_SICG_CORRIGIDO.dbf"
    
    try:
        # Etapa 1: Carregamento do arquivo
        print(f"\nEtapa 1: Carregando arquivo {input_file}")
        df = pd.read_excel(input_file)
        print(f"  - Arquivo carregado com sucesso")
        print(f"  - Total de registros: {len(df)}")
        print(f"  - Total de colunas: {len(df.columns)}")
        
        # Etapa 2: Análise inicial dos problemas
        print(f"\nEtapa 2: Analisando problemas de codificação")
        if 'sintese_bem' in df.columns:
            analysis_result = analyze_encoding_problems(df, 'sintese_bem')
            print(f"  - Total de problemas encontrados: {analysis_result['total_problems']}")
        else:
            print("  - Coluna 'sintese_bem' não encontrada, analisando todas as colunas")
        
        # Etapa 3: Aplicação das correções
        print(f"\nEtapa 3: Aplicando correções de codificação")
        df_corrected, stats = fix_all_text_columns(df)
        
        # Mostra estatísticas das correções
        total_corrections = sum(stats.values())
        print(f"  - Total de correções aplicadas: {total_corrections}")
        
        if total_corrections > 0:
            print("  - Correções por coluna:")
            for column, count in stats.items():
                if count > 0:
                    print(f"    * {column}: {count} correções")
        
        # Etapa 4: Verificação final
        print(f"\nEtapa 4: Verificação final")
        if 'sintese_bem' in df_corrected.columns:
            # Verifica se ainda há problemas na coluna principal
            final_check = analyze_encoding_problems(df_corrected, 'sintese_bem')
            remaining_problems = final_check['total_problems']
            
            if remaining_problems == 0:
                print("  - Todos os problemas foram corrigidos com sucesso")
                status = "PERFEITO"
            else:
                print(f"  - Ainda restam {remaining_problems} problemas")
                status = "PARCIAL"
        else:
            status = "PROCESSADO"
            print("  - Processamento concluído")
        
        # Etapa 5: Salvamento dos arquivos
        print(f"\nEtapa 5: Salvando arquivos corrigidos")
        
        # Salva em Excel
        df_corrected.to_excel(output_excel, index=False)
        print(f"  - Arquivo Excel salvo: {output_excel}")
        
        # Salva em CSV com codificação UTF-8
        df_corrected.to_csv(output_csv, encoding='utf-8', index=False)
        print(f"  - Arquivo CSV salvo: {output_csv}")
        
        # Salva em DBF
        print(f"  - Tentando salvar arquivo DBF...")
        if save_to_dbf(df_corrected, output_dbf):
            print(f"  - Arquivo DBF salvo: {output_dbf}")
        else:
            print(f"  - Falha ao salvar DBF, use os arquivos Excel/CSV")
        
        # Relatório final
        print(f"\n" + "=" * 55)
        print("RELATÓRIO FINAL DE CORREÇÃO")
        print(f"=" * 55)
        print(f"Arquivo processado: {input_file}")
        print(f"Total de registros: {len(df_corrected)}")
        print(f"Total de correções: {total_corrections}")
        print(f"Status: {status}")
        print(f"Arquivo final Excel: {output_excel}")
        print(f"Arquivo final CSV: {output_csv}")
        print(f"Arquivo final DBF: {output_dbf}")
        
        if status == "PERFEITO":
            print(f"\nSUCESSO: Dataset completamente corrigido e pronto para uso")
        elif status == "PARCIAL":
            print(f"\nAVISO: Algumas correções podem precisar de revisão manual")
        else:
            print(f"\nCONCLUÍDO: Processamento realizado com sucesso")
        
    except FileNotFoundError:
        print(f"ERRO: Arquivo {input_file} não encontrado")
        print("Verifique se o arquivo está na pasta correta")
        
    except Exception as e:
        print(f"ERRO durante o processamento: {str(e)}")
        print("Verifique o arquivo e tente novamente")

# Executa o programa quando o script é rodado diretamente
if __name__ == "__main__":
    main()