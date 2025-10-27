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
    Versão abrangente baseada nos problemas identificados nos dados SICG
    
    Argumentos:
    text: Texto a ser corrigido (string)
    
    Retorna:
    Texto com codificação corrigida
    """
    if pd.isna(text) or text is None:
        return text
    
    text_str = str(text)
    
    # Aplica correções sequenciais para evitar conflitos de caracteres especiais
    result = text_str
    
    # Remove caracteres de controle invisíveis primeiro
    result = result.replace(chr(141), '')
    result = result.replace(chr(157), '')
    result = result.replace(chr(173), '')
    result = result.replace(chr(8364), '')
    result = result.replace(chr(160), ' ')
    result = result.replace(chr(8194), ' ')
    result = result.replace(chr(8195), ' ')
    result = result.replace(chr(8201), ' ')
    
    # Problemas críticos identificados nos dados SICG
    result = result.replace('À‰', 'É')               # À‰rica → Érica
    result = result.replace('À€', 'à')               # À€ Praça → à Praça
    result = result.replace('Àntegro', 'Íntegro')    # Àntegro → Íntegro
    result = result.replace('Ãntegro', 'Íntegro')    # Ãntegro → Íntegro
    result = result.replace('FamÃlia', 'Família')    # FamÃlia → Família
    result = result.replace('caracterÃstica', 'característica')
    result = result.replace('caracterÃsticas', 'características')  
    result = result.replace('fÃsicas', 'físicas')
    result = result.replace('PrÃncipes', 'Príncipes')
    result = result.replace('OvÃdio', 'Ovídio')
    result = result.replace('ConstruÃda', 'Construída')
    result = result.replace('construÃdo', 'construído')
    result = result.replace('LuÃs', 'Luís')
    result = result.replace('PolÃcia', 'Polícia')
    result = result.replace('Ãntegras', 'íntegras')
    
    # Correções específicas baseadas na análise completa do dataset
    # Nomes de lugares e pessoas mais comuns
    result = result.replace('FlorianÃ³polis', 'Florianópolis')
    result = result.replace('BiguaÃ§u', 'Biguaçu')
    result = result.replace('ItaiÃ³polis', 'Itaiópolis')
    result = result.replace('JaraguÃ¡', 'Jaraguá')
    result = result.replace('SÃ£o', 'São')
    result = result.replace('TimbÃ³', 'Timbó')
    result = result.replace('AntÃ´nio', 'Antônio')
    result = result.replace('GetÃºlio', 'Getúlio')
    result = result.replace('JoÃ£o', 'João')
    result = result.replace('JosÃ©', 'José')
    result = result.replace('JerÃ´nimo', 'Jerônimo')
    result = result.replace('RepÃºblica', 'República')
    result = result.replace('RibeirÃ£o', 'Ribeirão')
    result = result.replace('VigÃ¡rio', 'Vigário')
    result = result.replace('VoluntÃ¡rio', 'Voluntário')
    result = result.replace('AmÃ©rica', 'América')
    result = result.replace('CÃ³rdova', 'Córdova')
    result = result.replace('CÃ´nego', 'Cônego')
    result = result.replace('HippÃ³lito', 'Hippólito')
    result = result.replace('SÃ¡lles', 'Salles')
    result = result.replace('MagalhÃ£es', 'Magalhães')
    result = result.replace('BarÃ£o', 'Barão')
    result = result.replace('LourenÃ§o', 'Lourenço')
    result = result.replace('GonÃ§alves', 'Gonçalves')
    result = result.replace('RosÃ¡rio', 'Rosário')
    
    # Palavras técnicas e tipos de bens comuns
    result = result.replace('EdificaÃ§Ã£o', 'Edificação')
    result = result.replace('ImÃ³vel', 'Imóvel')
    result = result.replace('PraÃ§a', 'Praça')
    result = result.replace('HerbÃ¡rio', 'Herbário')
    result = result.replace('HistÃ³rico', 'Histórico')
    result = result.replace('HIstÃ³rico', 'Histórico')  # Variação com maiúscula
    result = result.replace('ColÃ©gio', 'Colégio')
    result = result.replace('EscritÃ³rio', 'Escritório')
    result = result.replace('DepÃ³sito', 'Depósito')
    result = result.replace('cemitÃ©rio', 'cemitério')
    result = result.replace('AtÃ©', 'Até')
    result = result.replace('atÃ©', 'até')
    result = result.replace('TÃ©rreo', 'Térreo')
    result = result.replace('SÃ­tio', 'Sítio')
    result = result.replace('prÃ³ximo', 'próximo')
    result = result.replace('PrÃ³ximo', 'Próximo')
    result = result.replace('NÃºcleo', 'Núcleo')
    result = result.replace('PaixÃ£o', 'Paixão')
    
    # Estados e condições
    result = result.replace('PÃ©ssimo', 'Péssimo')
    result = result.replace('PÃºblico', 'Público')
    result = result.replace('nÃ£o', 'não')
    result = result.replace('conservaÃ§Ã£o', 'conservação')
    result = result.replace('preservaÃ§Ã£o', 'preservação')
    result = result.replace('tambÃ©m', 'também')
    
    # Bairros e localidades específicas
    result = result.replace('AlianÃ§a', 'Aliança')
    result = result.replace('BalneÃ¡rio', 'Balneário')
    result = result.replace('ConceiÃ§Ã£o', 'Conceição')
    result = result.replace('ParaguaÃ§Ãº', 'Paraguaçu')
    result = result.replace('Ãœecker', 'Üecker')  # Nome alemão
    result = result.replace('MÃ¼ller', 'Müller')  # Nome alemão comum
    result = result.replace('KÃ¶hler', 'Köhler')  # Nome alemão
    result = result.replace('BÃ¼ttner', 'Büttner')  # Nome alemão
    
    # Termos históricos e técnicos
    result = result.replace('sÃ©culo', 'século')
    result = result.replace('histÃ³rico', 'histórico')
    result = result.replace('eclÃ©tica', 'eclética')
    result = result.replace('edificaÃ§Ã£o', 'edificação')
    result = result.replace('edificaÃ§Ãµes', 'edificações')
    result = result.replace('ampliaÃ§Ãµes', 'ampliações')
    result = result.replace('alteraÃ§Ãµes', 'alterações')
    result = result.replace('forÃ§a', 'força')
    result = result.replace('quilÃ´metros', 'quilômetros')
    result = result.replace('agrÃ­cola', 'agrícola')
    result = result.replace('ImigraÃ§Ã£o', 'Imigração')
    result = result.replace('inscriÃ§Ã£o', 'inscrição')
    result = result.replace('perÃ­metro', 'perímetro')
    result = result.replace('perÃ­odo', 'período')
    result = result.replace('diÃ¡rias', 'diárias')
    result = result.replace('imÃ³vel', 'imóvel')
    result = result.replace('Ã¢mbito', 'âmbito')
    result = result.replace('sÃ³tÃ£o', 'sótão')
    
    # Termos de acesso e localização
    result = result.replace('acessÃ­vel', 'acessível')
    result = result.replace('estÃ¡', 'está')
    result = result.replace('fÃ¡cil', 'fácil')
    result = result.replace('importÃ¢ncia', 'importância')
    result = result.replace('pÃ©', 'pé')
    result = result.replace('veÃ­culo', 'veículo')
    result = result.replace('EndereÃ§o', 'Endereço')
    result = result.replace('ExpedicionÃ¡rio', 'Expedicionário')
    result = result.replace('inÃ­cio', 'início')
    result = result.replace('penÃºltima', 'penúltima')
    result = result.replace('ClÃnica', 'Clínica')
    result = result.replace('clÃnica', 'clínica')
    
    # Correções para caracteres únicos problemáticos
    result = result.replace('â€', '"')   # Aspas problemáticas
    result = result.replace('Pinheirinhoâ€,', 'Pinheirinho",')
    
    result = result.replace('nÂº', 'nº')             # nÂº → nº
    result = result.replace('Ã ', 'à ')              # Ã + espaço → à
    result = result.replace('À ', 'à ')              # À + espaço → à
    result = result.replace('Àº', 'º')               # À + º → º
    result = result.replace('ItajaÃ', 'Itajaí')      # Nome de cidade
    
    # Acentos básicos - padrão Ã + caractere (mais comuns)
    result = result.replace('Ã¡', 'á')
    result = result.replace('Ã£', 'ã')
    result = result.replace('Ã§', 'ç')
    result = result.replace('Ã©', 'é')
    result = result.replace('Ãª', 'ê')
    result = result.replace('Ã­', 'í')
    result = result.replace('Ã³', 'ó')
    result = result.replace('Ãº', 'ú')
    result = result.replace('Ã¨', 'è')
    result = result.replace('Ã¬', 'ì')
    result = result.replace('Ã²', 'ò')
    result = result.replace('Ã¹', 'ù')
    result = result.replace('Ã±', 'ñ')
    result = result.replace('Ã¢', 'â')
    result = result.replace('Ã´', 'ô')
    result = result.replace('Ãµ', 'õ')
    result = result.replace('Ã¤', 'ä')
    result = result.replace('Ã¶', 'ö')
    result = result.replace('Ã¼', 'ü')
    result = result.replace('Ã¥', 'å')
    result = result.replace('Ã¦', 'æ')
    result = result.replace('Ã«', 'ë')
    result = result.replace('Ã®', 'î')
    result = result.replace('Ã¯', 'ï')
    result = result.replace('Ã°', 'ð')
    result = result.replace('Ã¸', 'ø')
    result = result.replace('Ã»', 'û')
    result = result.replace('Ã½', 'ý')
    result = result.replace('Ã¾', 'þ')
    result = result.replace('Ã¿', 'ÿ')
    
    # Maiúsculas acentuadas
    result = result.replace('Ã‰', 'É')
    result = result.replace('Ã"', 'Ó')
    result = result.replace('Ã‡', 'Ç')
    result = result.replace('Ã†', 'Æ')
    result = result.replace('Ã„', 'Ä')
    result = result.replace('Ã…', 'Å')
    
    # Padrões Â problemáticos
    result = result.replace('Âº', 'º')
    result = result.replace('Âª', 'ª')
    result = result.replace('Â§', '§')
    result = result.replace('Â©', '©')
    result = result.replace('Â®', '®')
    result = result.replace('Â°', '°')
    result = result.replace('Â±', '±')
    result = result.replace('Â²', '²')
    result = result.replace('Â³', '³')
    result = result.replace('Â´', '´')
    result = result.replace('Âµ', 'µ')
    result = result.replace('Â¶', '¶')
    result = result.replace('Â·', '·')
    result = result.replace('Â¸', '¸')
    result = result.replace('Â¹', '¹')
    result = result.replace('Â»', '»')
    result = result.replace('Â¼', '¼')
    result = result.replace('Â½', '½')
    result = result.replace('Â¾', '¾')
    result = result.replace('Â¿', '¿')
    result = result.replace('Â¡', '¡')
    result = result.replace('Â¢', '¢')
    result = result.replace('Â£', '£')
    result = result.replace('Â¤', '¤')
    result = result.replace('Â¥', '¥')
    result = result.replace('Â¦', '¦')
    result = result.replace('Â¨', '¨')
    result = result.replace('Â«', '«')
    result = result.replace('Â¬', '¬')
    result = result.replace('Â¯', '¯')
    result = result.replace('Â€', '€')
    result = result.replace('Â ', ' ')

    
    # Remove outros caracteres de controle problemáticos (0-31 exceto 9,10,13)
    control_chars = [chr(i) for i in range(0, 32) if i not in [9, 10, 13]]
    for char in control_chars:
        result = result.replace(char, '')
    
    # Correções finais de múltiplos espaços
    result = re.sub(r'\s+', ' ', result)  # Múltiplos espaços → espaço único
    result = result.strip()               # Remove espaços do início/fim
    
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