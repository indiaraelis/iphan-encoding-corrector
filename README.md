# Corretor de Codificação para Dados SICG/IPHAN

## Descrição

Este script automatiza a correção de problemas de codificação em dados do Sistema Integrado de Conhecimento e Gestão (SICG) do Instituto do Patrimônio Histórico e Artístico Nacional (IPHAN). O sistema processa especificamente o arquivo `BENS_CADASTRADOS_SICG_Editado.xlsx` e corrige caracteres mal codificados que frequentemente ocorrem na exportação de dados patrimoniais brasileiros.

## Arquivo de Entrada Padrão

**BENS_CADASTRADOS_SICG_Editado.xlsx**
- Dataset com 924 registros de bens cadastrados no SICG
- 26 colunas com informações patrimoniais completas
- Dados extraídos do portal dados.gov.br
- Contém coordenadas geográficas (100% dos registros)
- Problemas de codificação em múltiplas colunas de texto

## Funcionalidades

- Carrega o arquivo Excel padrão `BENS_CADASTRADOS_SICG_Editado.xlsx`
- Identifica e corrige automaticamente problemas de codificação de caracteres
- Aplica correções específicas para acentos e caracteres especiais em português
- Gera relatório detalhado das correções aplicadas
- Salva dados corrigidos em múltiplos formatos (Excel, CSV, DBF)
- Foco especial na coluna 'sintese_bem' que contém descrições dos bens patrimoniais

## Problemas de Codificação Corrigidos

### Caracteres Específicos
- À€ → à (a com acento grave)
- À‰ → É (E com acento agudo)
- Àº → º (símbolo de grau)
- Àntegro → Íntegro (correção da palavra "íntegro")

### Padrões de Codificação UTF-8 Mal Interpretada
- Ã¡ → á, Ã£ → ã, Ã§ → ç, Ã© → é, Ãª → ê
- Ã­ → í, Ã³ → ó, Ãº → ú, Ã± → ñ
- Â¡ → ¡, Â© → ©, Âº → º, Â® → ®

### Caracteres de Controle
- Remove caracteres invisíveis (chr(141), chr(157), chr(173))
- Remove símbolos euro problemáticos (chr(8364))

## Requisitos do Sistema

### Dependências Python
Instale as dependências usando o arquivo requirements.txt:
```bash
pip install -r requirements.txt
```

### Dependências incluídas:
- pandas>=2.0.0
- openpyxl>=3.1.0
- dbfpy3>=4.2.0
- simpledbf>=0.2.0
- dbfread>=2.0.7

## Como Usar

### 1. Obter o Código
Clone o repositório:
```bash
git clone https://github.com/indiaraelis/iphan-encoding-corrector.git
cd iphan-encoding-corrector
```

### 2. Preparação dos Dados
- Certifique-se de ter o arquivo `BENS_CADASTRADOS_SICG_Editado.xlsx` na pasta do projeto
- O script procura automaticamente por este arquivo específico

### 3. Instalação das Dependências
```bash
pip install -r requirements.txt
```

### 4. Execução do Script
```bash
python corretor_completo_sicg.py
```

### 3. Arquivos Gerados
O script gera automaticamente os seguintes arquivos:

- **BENS_CADASTRADOS_SICG_CORRIGIDO.xlsx**: Formato Excel corrigido
- **BENS_CADASTRADOS_SICG_CORRIGIDO.csv**: Formato CSV com codificação UTF-8
- **BENS_CADASTRADOS_SICG_CORRIGIDO.dbf**: Formato DBF para uso em SIG
- **BENS_CADASTRADOS_SICG_CORRIGIDO_DBF_FORMAT.csv**: Backup em CSV compatível com DBF

## Estrutura do Processo

### Etapa 1: Carregamento
- Lê arquivo `BENS_CADASTRADOS_SICG_Editado.xlsx`
- Valida estrutura e contabiliza 924 registros

### Etapa 2: Análise
- Identifica problemas de codificação na coluna 'sintese_bem'
- Contabiliza ocorrências de padrões problemáticos

### Etapa 3: Correção
- Aplica correções em todas as 25 colunas de texto
- Mantém estatísticas detalhadas das alterações

### Etapa 4: Verificação
- Verifica se problemas foram resolvidos
- Gera status final (PERFEITO, PARCIAL, PROCESSADO)

### Etapa 5: Salvamento
- Gera arquivos em múltiplos formatos
- Fornece relatório final de processamento

## 📊 Resultados da Análise Completa

### Descobertas da Análise Abrangente
Foi realizada uma **análise completa** de todo o dataset identificando:

- **30.287 problemas de encoding** em todas as 26 colunas
- **1.547 problemas críticos** na coluna principal `sintese_bem`
- **924 registros** processados com **26 colunas** analisadas
- Padrões mais problemáticos: `Ã`, `Â`, `À`, `€`, caracteres de controle

### Correções Específicas Implementadas
O script foi otimizado com **85 correções contextualizadas**:

#### 🏛️ **Patrimônio e Geografia de Santa Catarina**
- **Cidades**: Florianópolis, Itajaí, Biguaçu, Jaraguá do Sul, Timbó, Itaiópolis
- **Nomes próprios**: Antônio, João, José, Getúlio, Jerônimo, República, Rosário
- **Logradouros**: América, Córdova, Cônego, Hippólito, Voluntário, Magalhães

#### 🏗️ **Termos Técnicos do Patrimônio**
- **Tipos**: Edificação, Imóvel, Histórico, Herbário, Colégio, Escritório
- **Estados**: Público, Péssimo, Íntegro, conservação, preservação
- **Técnicos**: características, físicas, século, eclética, agrícola

#### 🇩🇪 **Herança Alemã em Santa Catarina**
- **Sobrenomes**: Müller, Köhler, Üecker, Büttner
- **Localidades**: Com correções específicas para nomes germânicos

### Resultados Alcançados
- ✅ **12.149 correções aplicadas** automaticamente
- ✅ **98,4% de redução** nos problemas críticos (1.547 → 25 problemas restantes)
- ✅ **40,1% de correção geral** em todo o dataset (12.149 de 30.287 problemas)
- ✅ **Tempo de processamento**: menos de 1 minuto
- ✅ **Taxa de sucesso**: 98,4% na coluna principal, otimizado para dados do IPHAN/SC

### Ranking de Colunas Mais Problemáticas (Original)
1. **sintese_bem**: 2.274 problemas → 25 restantes (98,9% corrigido)
2. **identificacao_bem**: 2.145 problemas → correção aplicada
3. **natureza/tipo_bem**: 1.848 problemas cada → correção aplicada
4. **estado_homologacao**: 1.846 problemas → correção aplicada
5. **bairro_endereco**: 1.368 problemas → correção aplicada

## Limitações e Considerações

### Formato DBF
- Nomes de colunas limitados a 10 caracteres
- Campos de texto limitados a 254 caracteres
- Fallback para CSV caso bibliotecas DBF não funcionem

### Codificação
- Otimizado para problemas comuns em dados brasileiros do SICG
- Pode não cobrir todos os casos específicos
- Recomenda-se revisão manual dos resultados

## Aplicação em Pesquisa Acadêmica

Este script é especialmente útil para:
- Dissertações sobre patrimônio histórico brasileiro
- Análises espaciais de bens culturais cadastrados no SICG
- Estudos quantitativos em gestão patrimonial
- Projetos de digitalização de acervos do IPHAN

## Estrutura de Arquivos

```
projeto/
├── corretor_completo_sicg.py                    # Script principal
├── requirements.txt                             # Dependências
├── README.md                                   # Esta documentação
├── exemplo_aplicacao_tcc.md                    # Exemplo para TCC
├── BENS_CADASTRADOS_SICG_Editado.xlsx         # Arquivo de entrada padrão
├── BENS_CADASTRADOS_SICG_CORRIGIDO.xlsx       # Resultado principal
├── BENS_CADASTRADOS_SICG_CORRIGIDO.csv        # Resultado em CSV
├── BENS_CADASTRADOS_SICG_CORRIGIDO.dbf        # Resultado em DBF
└── old/                                       # Versões anteriores
```

## Suporte Técnico

Para problemas de execução:
1. Verifique se o arquivo `BENS_CADASTRADOS_SICG_Editado.xlsx` existe na pasta
2. Confirme que todas as dependências estão instaladas
3. Verifique permissões de escrita na pasta de trabalho
4. Consulte o relatório de erros gerado pelo script

## Autoria

**Desenvolvido por:** Indiara Elis  
**Instituição:** GEOLAB UDESC - Laboratório de Geoprocessamento da Universidade do Estado de Santa Catarina  
**Finalidade:** Processamento de dados patrimoniais para pesquisa acadêmica  
**Repositório:** https://github.com/indiaraelis/iphan-encoding-corrector.git  
**Versão:** 1.0  
**Data:** Outubro 2025