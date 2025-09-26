#GERAR RELATÓRIO
import pandas as pd
import docx
import re
import os
import sys
from datetime import datetime
from collections import defaultdict

def extrair_codigos_word_completos(caminho_arquivo):
    """Extrai os códigos originais da primeira coluna do Word, filtrando apenas normas."""
    try:
        documento = docx.Document(caminho_arquivo)
        codigos = []
        prefixos_validos = ('NBR', 'ISO', 'Lei', 'Resolução', 'Decreto', 'ABNT')
        
        for tabela in documento.tables:
            for i, linha in enumerate(tabela.rows):
                if i < 1:  # pula cabeçalho
                    continue
                
                if len(linha.cells) > 0:
                    texto_celula = linha.cells[0].text.strip()
                    
                    # Filtra apenas normas válidas e remove títulos/seções
                    if (texto_celula and 
                        any(prefixo in texto_celula for prefixo in prefixos_validos) and
                        not any(palavra in texto_celula.lower() for palavra in [
                            'título', 'código', 'documentos referentes', 'documentos advindos'
                        ]) and
                        re.search(r'\d{4}', texto_celula)):  # Garante que tem ano (é uma norma)
                        codigos.append(texto_celula)
        
        print(f"Total de normas válidas lidas do Word: {len(codigos)}")
        return codigos
    except Exception as e:
        print(f"Erro ao ler o arquivo Word: {e}")
        return []

def normalizar_versao_especifica(texto):
    """Normaliza a versão específica para comparação exata."""
    if not isinstance(texto, str):
        return "original"
    
    texto = texto.lower().strip()
    
    # Remove textos indesejados
    if any(termo in texto for termo in ['documentos advindos', 'documentos referentes']):
        return "filter_out"
    
    texto = texto.replace('versão', 'versao').replace('versdo', 'versao')
    
    # SE for uma norma simples sem indicação de versão, trata como "qualquer_versao"
    if not any(termo in texto for termo in ['errata', 'versao', 'emenda', 'corrigida']):
        return "qualquer_versao"
    
    # Extrai o tipo e número da versão
    if 'errata' in texto:
        match = re.search(r'errata\s*(\d+)', texto)
        if match:
            return f"errata_{match.group(1)}"
        else:
            return "errata"
    elif 'versao corrigida' in texto:
        match = re.search(r'versao corrigida\s*(\d+)', texto)
        if match:
            return f"versao_corrigida_{match.group(1)}"
        else:
            return "versao_corrigida"
    elif 'emenda' in texto:
        match = re.search(r'emenda\s*(\d+)', texto)
        if match:
            return f"emenda_{match.group(1)}"
        else:
            return "emenda"
    else:
        return "original"

def gerar_chave_exata(texto):
    """Gera chave EXATA para comparação."""
    if not isinstance(texto, str):
        return ""
    
    # Filtra linhas que não são normas
    if any(termo in texto.lower() for termo in ['documentos advindos', 'documentos referentes']):
        return ""
    
    # Extrai código base (NBR 13133:2021)
    codigo_base = extrair_codigo_base(texto)
    if not codigo_base:
        return ""
    
    # Extrai versão específica normalizada
    versao_especifica = normalizar_versao_especifica(texto)
    
    if versao_especifica == "filter_out":
        return ""
    
    return f"{codigo_base}||{versao_especifica}"

def extrair_codigo_base(texto):
    """Extrai apenas a parte base do código."""
    if not isinstance(texto, str):
        return ""
    
    texto = texto.strip()
    
    # Filtra linhas que não são normas
    if any(termo in texto.lower() for termo in ['documentos advindos', 'documentos referentes']):
        return ""
    
    padrao = re.search(r'(?:ABNT\s+)?(?:NBR|ISO)\s+(\d+(?:-\d+)*)\s*:\s*(\d{4})', texto, re.IGNORECASE)
    if padrao:
        numero = padrao.group(1)
        ano = padrao.group(2)
        return f"NBR {numero}:{ano}"
    
    padrao_fallback = re.search(r'(\d+(?:-\d+)*)\s*:\s*(\d{4})', texto)
    if padrao_fallback:
        numero = padrao_fallback.group(1)
        ano = padrao_fallback.group(2)
        return f"NBR {numero}:{ano}"
    
    return ""

def ler_normas_excel(caminho_excel):
    """Lê o Excel e processa as normas com chaves exatas."""
    try:
        df = pd.read_excel(caminho_excel)
    except Exception as e:
        raise ValueError(f"Erro ao abrir o Excel: {e}")

    colunas = [c.lower() for c in df.columns]

    if "codigo" not in colunas:
        raise ValueError("O Excel deve conter uma coluna chamada 'Codigo'.")
    if "data_publicacao" not in colunas:
        raise ValueError("O Excel deve conter uma coluna chamada 'Data_Publicacao'.")

    df.rename(columns={df.columns[colunas.index("codigo")]: "Codigo",
                       df.columns[colunas.index("data_publicacao")]: "Data_Publicacao"}, inplace=True)

    df["Codigo"] = df["Codigo"].astype(str)
    df["Chave_Exata"] = df["Codigo"].apply(gerar_chave_exata)
    df["Chave_Base"] = df["Codigo"].apply(extrair_codigo_base)

    return df

def buscar_correspondencia_inteligente(chave_exata_word, codigo_base_word, mapa_excel, mapa_base_excel):
    """Busca correspondência de forma inteligente."""
    
    # 1. Primeiro tenta correspondência EXATA
    if chave_exata_word and chave_exata_word in mapa_excel:
        return mapa_excel[chave_exata_word], "exata"
    
    # 2. Se a norma do Word é "qualquer_versao" (ex: NBR 13133:2021 sem especificação)
    if chave_exata_word and "||qualquer_versao" in chave_exata_word:
        if codigo_base_word in mapa_base_excel:
            # Pega a primeira versão disponível (normalmente a mais recente)
            correspondente = mapa_base_excel[codigo_base_word][0]
            return correspondente, "base"
    
    # 3. Se não encontrou, retorna None
    return None, "nao_encontrada"

def gerar_relatorio_simplificado(codigos_word, df_abnt):
    """Gera relatório apenas com as 3 colunas solicitadas."""
    
    # Cria mapas do Excel
    mapa_excel_exato = {}
    mapa_base_excel = defaultdict(list)
    
    for _, row in df_abnt.iterrows():
        chave_exata = row['Chave_Exata']
        chave_base = row['Chave_Base']
        
        if chave_exata:
            mapa_excel_exato[chave_exata] = {
                'Codigo': row['Codigo'],
                'Data_Publicacao': row['Data_Publicacao']
            }
        
        if chave_base:
            mapa_base_excel[chave_base].append({
                'Codigo': row['Codigo'],
                'Data_Publicacao': row['Data_Publicacao']
            })
    
    dados_relatorio = []
    
    for codigo_w in codigos_word:
        chave_exata_word = gerar_chave_exata(codigo_w)
        codigo_base_word = extrair_codigo_base(codigo_w)
        
        # Pula linhas que não são normas (como "Documentos advindos da ABNT")
        if not chave_exata_word and not codigo_base_word:
            continue
            
        # Busca correspondência
        correspondente, tipo_correspondencia = buscar_correspondencia_inteligente(
            chave_exata_word, codigo_base_word, mapa_excel_exato, mapa_base_excel
        )
        
        if correspondente:
            linha_relatorio = {
                'Norma do Documento Word': codigo_w,
                'Norma Correspondente no Excel': correspondente['Codigo'],
                'Data de Publicação': correspondente['Data_Publicacao']
            }
        else:
            linha_relatorio = {
                'Norma do Documento Word': codigo_w,
                'Norma Correspondente no Excel': 'Não encontrada',
                'Data de Publicação': ''
            }
        
        dados_relatorio.append(linha_relatorio)
    
    return dados_relatorio

def main():
    """Função principal."""
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
    except NameError:
        script_dir = os.getcwd()

    word_filename = 'PQ 03 Anexo III - Lista Mestra de Documentos de Origem Externa 095.docx'
    excel_filename = 'normas coleção.xlsx'

    arquivo_word = os.path.join(script_dir, word_filename)
    arquivo_excel = os.path.join(script_dir, excel_filename)

    if not os.path.exists(arquivo_word):
        print(f"ERRO: Arquivo Word não encontrado.")
        sys.exit()
    if not os.path.exists(arquivo_excel):
        print(f"ERRO: Arquivo Excel não encontrado.")
        sys.exit()

    print("Iniciando a leitura do arquivo Word...")
    codigos_word = extrair_codigos_word_completos(arquivo_word)

    if not codigos_word:
        print("\nAVISO: Nenhuma norma válida foi encontrada no arquivo Word.")
        return

    print(f"Iniciando a leitura do arquivo Excel...")
    df_abnt = ler_normas_excel(arquivo_excel)
    print(f"Arquivo Excel lido com sucesso. Total de normas: {len(df_abnt)}")
    
    # Gera relatório simplificado
    dados_relatorio = gerar_relatorio_simplificado(codigos_word, df_abnt)
    
    # Cria DataFrame apenas com as 3 colunas
    df_relatorio = pd.DataFrame(dados_relatorio)
    
    # Formata a data
    df_relatorio['Data de Publicação'] = pd.to_datetime(
        df_relatorio['Data de Publicação'], errors='coerce'
    ).dt.strftime('%d/%m/%Y')
    
    # Remove linhas completamente vazias (caso ainda existam)
    df_relatorio = df_relatorio.dropna(how='all')
    
    # Salva relatório simplificado
    nome_arquivo_saida = "Relatorio_Normas.xlsx"
    caminho_saida_excel = os.path.join(script_dir, nome_arquivo_saida)
    
    try:
        df_relatorio.to_excel(caminho_saida_excel, index=False, 
                             columns=['Norma do Documento Word', 
                                     'Norma Correspondente no Excel', 
                                     'Data de Publicação'])
        
        print("\n" + "="*60)
        print("RELATÓRIO SIMPLIFICADO GERADO COM SUCESSO!")
        print("="*60)
        print(f"Total de normas processadas: {len(df_relatorio)}")
        print(f"Colunas no relatório:")
        print(f"1. Norma do Documento Word")
        print(f"2. Norma Correspondente no Excel") 
        print(f"3. Data de Publicação")
        print("="*60)
        print(f"Arquivo salvo em: {caminho_saida_excel}")
        
        # Mostra uma amostra do relatório
        print("\nAmostra do relatório:")
        print(df_relatorio.head(10).to_string(index=False))
        
    except Exception as e:
        print(f"ERRO AO SALVAR: {e}")

if __name__ == "__main__":
    main()