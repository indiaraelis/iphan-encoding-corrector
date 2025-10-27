#!/usr/bin/env python3
"""
Script para análise completa de problemas de encoding em todas as colunas do dataset SICG
"""

import pandas as pd
import re
from collections import Counter

def analyze_encoding_problems(filename):
    """Analisa problemas de encoding em todas as colunas do arquivo"""
    
    print("ANÁLISE COMPLETA DE PROBLEMAS DE ENCODING")
    print("=" * 60)
    
    # Carrega o arquivo
    try:
        df = pd.read_excel(filename)
        print(f"Arquivo carregado: {filename}")
        print(f"Total de registros: {len(df)}")
        print(f"Total de colunas: {len(df.columns)}")
        print()
    except Exception as e:
        print(f"Erro ao carregar arquivo: {e}")
        return
    
    # Padrões problemáticos comuns
    problem_patterns = {
        'Â': r'Â',          # Problemas com Â
        'Ã': r'Ã',          # Problemas com Ã  
        'À': r'À',          # Problemas com À
        '€': r'€',          # Símbolo euro problemático
        '': r'',          # Caractere de controle
        '­': r'­',          # Hífen invisível
        'ï¿½': r'ï¿½',      # Caractere de substituição
        '¿': r'¿',          # Caractere problemático
        '½': r'½',          # Fração problemática
        '¼': r'¼',          # Fração problemática  
        '¾': r'¾',          # Fração problemática
        '°': r'°'           # Grau problemático quando mal codificado
    }
    
    all_problems = {}
    total_problems_found = 0
    
    # Analisa cada coluna
    for col in df.columns:
        if df[col].dtype == 'object':  # Apenas colunas de texto
            print(f"\nANALISANDO COLUNA: {col}")
            print("-" * 40)
            
            col_problems = {}
            col_total = 0
            
            # Converte para string e analisa
            col_text = df[col].astype(str)
            
            # Verifica cada padrão problemático
            for pattern_name, pattern in problem_patterns.items():
                matches = col_text.str.contains(pattern, na=False).sum()
                if matches > 0:
                    col_problems[pattern_name] = matches
                    col_total += matches
                    print(f"  - Padrão '{pattern_name}': {matches} ocorrências")
            
            # Se encontrou problemas, coleta exemplos específicos
            if col_total > 0:
                print(f"  - TOTAL na coluna: {col_total} problemas")
                
                # Coleta exemplos únicos de problemas
                problem_examples = set()
                for idx, text in col_text.items():
                    if pd.notna(text) and any(pattern in text for pattern in problem_patterns.values()):
                        # Extrai palavras com problemas
                        words = re.findall(r'\S*[ÂÃÀ€­ï¿½¿½¼¾°]\S*', text)
                        problem_examples.update(words[:5])  # Máximo 5 exemplos por linha
                        if len(problem_examples) >= 20:  # Máximo 20 exemplos por coluna
                            break
                
                if problem_examples:
                    print("  - Exemplos de palavras problemáticas:")
                    for example in sorted(list(problem_examples)[:15]):  # Mostra até 15 exemplos
                        print(f"    * {example}")
                
                all_problems[col] = {
                    'patterns': col_problems,
                    'total': col_total,
                    'examples': list(problem_examples)
                }
                total_problems_found += col_total
            else:
                print("  - Nenhum problema encontrado")
    
    # Resumo final
    print("\n" + "=" * 60)
    print("RESUMO GERAL DOS PROBLEMAS ENCONTRADOS")
    print("=" * 60)
    print(f"Total de problemas em todo o dataset: {total_problems_found}")
    print(f"Colunas com problemas: {len(all_problems)}")
    
    if all_problems:
        print("\nRanking de colunas com mais problemas:")
        sorted_cols = sorted(all_problems.items(), key=lambda x: x[1]['total'], reverse=True)
        for i, (col, data) in enumerate(sorted_cols[:10], 1):
            print(f"{i:2d}. {col}: {data['total']} problemas")
    
    # Análise de padrões específicos únicos
    print("\n" + "=" * 60) 
    print("PADRÕES ESPECÍFICOS ENCONTRADOS")
    print("=" * 60)
    
    all_unique_problems = set()
    for col_data in all_problems.values():
        all_unique_problems.update(col_data['examples'])
    
    # Agrupa por tipo de problema
    print("\nPadrões únicos que precisam de correção:")
    unique_sorted = sorted(list(all_unique_problems))
    
    # Categoriza os problemas
    categories = {
        'Ã + caractere': [],
        'Â + caractere': [], 
        'À + caractere': [],
        'Outros símbolos': [],
        'Caracteres especiais': []
    }
    
    for problem in unique_sorted:
        if 'Ã' in problem and len(problem) > 1:
            categories['Ã + caractere'].append(problem)
        elif 'Â' in problem and len(problem) > 1:
            categories['Â + caractere'].append(problem) 
        elif 'À' in problem and len(problem) > 1:
            categories['À + caractere'].append(problem)
        elif any(char in problem for char in ['€', '', '­']):
            categories['Caracteres especiais'].append(problem)
        else:
            categories['Outros símbolos'].append(problem)
    
    for category, problems in categories.items():
        if problems:
            print(f"\n{category}:")
            for problem in problems[:20]:  # Máximo 20 por categoria
                print(f"  - {problem}")
    
    return all_problems, total_problems_found

if __name__ == "__main__":
    # Analisa o arquivo original
    problems, total = analyze_encoding_problems("BENS_CADASTRADOS_SICG_Editado.xlsx")
    
    print("\n" + "=" * 60)
    print("SUGESTÕES PARA CORREÇÃO NO CÓDIGO")
    print("=" * 60)
    
    if problems:
        print("Adicione as seguintes correções ao script:")
        print()
        
        # Gera sugestões de correção baseadas nos padrões encontrados
        all_examples = []
        for col_data in problems.values():
            all_examples.extend(col_data['examples'])
        
        unique_examples = list(set(all_examples))
        
        # Tenta inferir correções automáticas
        print("# Correções sugeridas (revisar manualmente):")
        for example in sorted(unique_examples)[:50]:  # Máximo 50 sugestões
            if 'Ã¡' in example:
                suggested = example.replace('Ã¡', 'á')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            elif 'Ã£' in example:
                suggested = example.replace('Ã£', 'ã')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            elif 'Ã§' in example:
                suggested = example.replace('Ã§', 'ç')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            elif 'Ã©' in example:
                suggested = example.replace('Ã©', 'é')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            elif 'Ã­' in example:
                suggested = example.replace('Ã­', 'í')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            elif 'Ã³' in example:
                suggested = example.replace('Ã³', 'ó')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            elif 'Ãº' in example:
                suggested = example.replace('Ãº', 'ú')
                print(f"result = result.replace('{example}', '{suggested}')  # {example} → {suggested}")
            else:
                print(f"# Revisar manualmente: '{example}'")