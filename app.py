import streamlit as st
import pandas as pd
import docx
from docx.shared import Pt
import re
import io
from datetime import datetime
from collections import defaultdict


# SEÇÃO 1: LÓGICA PARA ATUALIZAR O ARQUIVO WORD


def processar_atualizacao_word(arquivo_bytes, nova_data_col4, nova_data_col5):
    """
    Recebe os bytes de um arquivo Word e as novas datas,
    processa a atualização e retorna os bytes do novo arquivo.
    """
    try:
        documento = docx.Document(io.BytesIO(arquivo_bytes))

        for tabela in documento.tables:
            for i, linha in enumerate(tabela.rows):
                # Pula as duas primeiras linhas (cabeçalhos)
                if i < 2:
                    continue

                if len(linha.cells) < 5:
                    continue

                texto_celula_1 = linha.cells[0].text.strip()
                
                # Lógica para pular títulos e linhas vazias, focando apenas em normas
                prefixos_validos = ('NBR', 'ISO', 'Lei', 'Resolução', 'Decreto', 'ABNT')
                if not texto_celula_1 or not any(prefixo in texto_celula_1 for prefixo in prefixos_validos):
                    continue

                # Se a linha for válida, atualiza as datas
                if nova_data_col4:
                    celula = linha.cells[3]
                    celula.text = '' # Limpa a célula
                    paragrafo = celula.paragraphs[0]
                    run = paragrafo.add_run(nova_data_col4)
                    run.font.name = 'Aptos Light'
                    run.font.size = Pt(10)

                if nova_data_col5:
                    celula = linha.cells[4]
                    celula.text = '' # Limpa a célula
                    paragrafo = celula.paragraphs[0]
                    run = paragrafo.add_run(nova_data_col5)
                    run.font.name = 'Aptos Light'
                    run.font.size = Pt(10)
        
        # Salva o documento modificado em um objeto de bytes em memória
        bio = io.BytesIO()
        documento.save(bio)
        return bio.getvalue()

    except Exception as e:
        st.error(f"ERRO AO PROCESSAR O ARQUIVO WORD: {e}")
        return None


# SEÇÃO 2: LÓGICA PARA GERAR O RELATÓRIO DE COMPARAÇÃO
# (Adaptado do seu segundo script)

# --- Funções auxiliares do script de relatório ---
def extrair_codigos_word_completos(arquivo_bytes):
    try:
        documento = docx.Document(io.BytesIO(arquivo_bytes))
        codigos = []
        prefixos_validos = ('NBR', 'ISO', 'Lei', 'Resolução', 'Decreto', 'ABNT')
        for tabela in documento.tables:
            for i, linha in enumerate(tabela.rows):
                if i < 1: continue
                if len(linha.cells) > 0:
                    texto_celula = linha.cells[0].text.strip()
                    if (texto_celula and 
                        any(prefixo in texto_celula for prefixo in prefixos_validos) and
                        not any(palavra in texto_celula.lower() for palavra in ['título', 'código', 'documentos referentes', 'documentos advindos']) and
                        re.search(r'\d{4}', texto_celula)):
                        codigos.append(texto_celula)
        return codigos
    except Exception as e:
        st.error(f"Erro ao ler o arquivo Word: {e}")
        return []

def normalizar_versao_especifica(texto):
    if not isinstance(texto, str): return "original"
    texto = texto.lower().strip()
    if any(termo in texto for termo in ['documentos advindos', 'documentos referentes']): return "filter_out"
    texto = texto.replace('versão', 'versao').replace('versdo', 'versao')
    if not any(termo in texto for termo in ['errata', 'versao', 'emenda', 'corrigida']): return "qualquer_versao"
    if 'errata' in texto:
        match = re.search(r'errata\s*(\d+)', texto)
        return f"errata_{match.group(1)}" if match else "errata"
    elif 'versao corrigida' in texto:
        match = re.search(r'versao corrigida\s*(\d+)', texto)
        return f"versao_corrigida_{match.group(1)}" if match else "versao_corrigida"
    elif 'emenda' in texto:
        match = re.search(r'emenda\s*(\d+)', texto)
        return f"emenda_{match.group(1)}" if match else "emenda"
    else: return "original"

def extrair_codigo_base(texto):
    if not isinstance(texto, str): return ""
    texto = texto.strip()
    if any(termo in texto.lower() for termo in ['documentos advindos', 'documentos referentes']): return ""
    padrao = re.search(r'(?:ABNT\s+)?(?:NBR|ISO)\s+(\d+(?:-\d+)*)\s*:\s*(\d{4})', texto, re.IGNORECASE)
    if padrao: return f"NBR {padrao.group(1)}:{padrao.group(2)}"
    padrao_fallback = re.search(r'(\d+(?:-\d+)*)\s*:\s*(\d{4})', texto)
    if padrao_fallback: return f"NBR {padrao_fallback.group(1)}:{padrao_fallback.group(2)}"
    return ""

def gerar_chave_exata(texto):
    if not isinstance(texto, str): return ""
    if any(termo in texto.lower() for termo in ['documentos advindos', 'documentos referentes']): return ""
    codigo_base = extrair_codigo_base(texto)
    if not codigo_base: return ""
    versao_especifica = normalizar_versao_especifica(texto)
    if versao_especifica == "filter_out": return ""
    return f"{codigo_base}||{versao_especifica}"

def ler_normas_excel(arquivo_bytes):
    try:
        df = pd.read_excel(io.BytesIO(arquivo_bytes))
        colunas = [c.lower() for c in df.columns]
        if "codigo" not in colunas: raise ValueError("O Excel deve conter uma coluna chamada 'Codigo'.")
        if "data_publicacao" not in colunas: raise ValueError("O Excel deve conter uma coluna chamada 'Data_Publicacao'.")
        df.rename(columns={df.columns[colunas.index("codigo")]: "Codigo", df.columns[colunas.index("data_publicacao")]: "Data_Publicacao"}, inplace=True)
        df["Codigo"] = df["Codigo"].astype(str)
        df["Chave_Exata"] = df["Codigo"].apply(gerar_chave_exata)
        df["Chave_Base"] = df["Codigo"].apply(extrair_codigo_base)
        return df
    except Exception as e:
        st.error(f"Erro ao ler o arquivo Excel: {e}")
        return None

def buscar_correspondencia_inteligente(chave_exata_word, codigo_base_word, mapa_excel, mapa_base_excel):
    if chave_exata_word and chave_exata_word in mapa_excel:
        return mapa_excel[chave_exata_word], "exata"
    if chave_exata_word and "||qualquer_versao" in chave_exata_word:
        if codigo_base_word in mapa_base_excel:
            return mapa_base_excel[codigo_base_word][0], "base"
    return None, "nao_encontrada"

def gerar_relatorio_simplificado(codigos_word, df_abnt):
    mapa_excel_exato = {}
    mapa_base_excel = defaultdict(list)
    for _, row in df_abnt.iterrows():
        chave_exata = row['Chave_Exata']
        chave_base = row['Chave_Base']
        if chave_exata:
            mapa_excel_exato[chave_exata] = {'Codigo': row['Codigo'], 'Data_Publicacao': row['Data_Publicacao']}
        if chave_base:
            mapa_base_excel[chave_base].append({'Codigo': row['Codigo'], 'Data_Publicacao': row['Data_Publicacao']})
    
    dados_relatorio = []
    for codigo_w in codigos_word:
        chave_exata_word = gerar_chave_exata(codigo_w)
        codigo_base_word = extrair_codigo_base(codigo_w)
        if not chave_exata_word and not codigo_base_word: continue
        
        correspondente, _ = buscar_correspondencia_inteligente(chave_exata_word, codigo_base_word, mapa_excel_exato, mapa_base_excel)
        
        if correspondente:
            linha = {'Norma do Documento Word': codigo_w, 'Norma Correspondente no Excel': correspondente['Codigo'], 'Data de Publicação': correspondente['Data_Publicacao']}
        else:
            linha = {'Norma do Documento Word': codigo_w, 'Norma Correspondente no Excel': 'Não encontrada', 'Data de Publicação': ''}
        dados_relatorio.append(linha)
    
    df_relatorio = pd.DataFrame(dados_relatorio)
    df_relatorio['Data de Publicação'] = pd.to_datetime(df_relatorio['Data de Publicação'], errors='coerce').dt.strftime('%d/%m/%Y')
    return df_relatorio.dropna(how='all')

# Função para converter DataFrame para Excel em memória para download
@st.cache_data
def to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Relatorio')
    processed_data = output.getvalue()
    return processed_data


# SEÇÃO 3: INTERFACE DO USUÁRIO COM STREAMLIT

st.set_page_config(page_title="Automação ABNT", layout="wide", page_icon="👩‍💻")

st.title("Lista mestra - documentos de origem externa")
st.markdown("Use o menu na barra lateral para escolher a funcionalidade desejada")

# --- Menu Lateral ---
st.sidebar.title("OPÇÕES")
opcao = st.sidebar.radio(
    "Escolha a ferramenta:",
    ("Atualizar datas do arquivo PQ 03", "Comparar normas do PQ 03 com a nossa coleção ABNT")
)

# --- Página 1: Atualizar Datas no Word ---
if opcao == "Atualizar datas do arquivo PQ 03":
    st.header("Atualizar datas do PQ 03")
    
    word_file_update = st.file_uploader("Anexe o arquivo Word (.docx) que deseja atualizar", type=['docx'], key="word_updater")
    
    if word_file_update:
        st.subheader("Digite as novas datas")
        col1, col2 = st.columns(2)
        with col1:
            nova_data_col4 = st.text_input("Última Data de Verificação (Coluna 4)")
        with col2:
            nova_data_col5 = st.text_input("Próxima Data de Verificação (Coluna 5)")
            
        if st.button("✨ Atualizar Datas no Documento"):
            if not nova_data_col4 and not nova_data_col5:
                st.warning("Por favor, insira pelo menos uma data para continuar.")
            else:
                with st.spinner("Atualizando o documento, aguarde."):
                    bytes_do_arquivo = word_file_update.getvalue()
                    arquivo_modificado = processar_atualizacao_word(bytes_do_arquivo, nova_data_col4, nova_data_col5)
                
                if arquivo_modificado:
                    st.success("Documento atualizado com sucesso!")
                    st.download_button(
                        label="📥 Baixar Arquivo Word Atualizado",
                        data=arquivo_modificado,
                        file_name=f"ATUALIZADO_{word_file_update.name}",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )

# --- Página 2: Gerar Relatório de Normas ---
elif opcao == "Comparar normas do PQ 03 com a nossa coleção ABNT":
    st.header("Gerar Relatório")
    
    st.markdown("Esta ferramenta compara as normas do PQ 03 com as normas da nossa coleção ABNT.")
    
    col1, col2 = st.columns(2)
    with col1:
        word_file_report = st.file_uploader("Anexe o arquivo Word PQ 03", type=['docx'], key="word_report")
    with col2:
        excel_file_report = st.file_uploader("Anexe a planilha Excel com nossa coleção", type=['xlsx'], key="excel_report")

    if word_file_report and excel_file_report:
        if st.button("📊 Gerar Relatório de Comparação"):
            with st.spinner("Lendo e comparando os arquivos, isso pode levar tempinho."):
                codigos_word = extrair_codigos_word_completos(word_file_report.getvalue())
                
                if not codigos_word:
                    st.warning("Nenhuma norma válida foi encontrada no arquivo Word para comparação.")
                else:
                    df_abnt = ler_normas_excel(excel_file_report.getvalue())
                    if df_abnt is not None:
                        df_resultado = gerar_relatorio_simplificado(codigos_word, df_abnt)
                        
                        st.success(f"Relatório gerado com sucesso! {len(df_resultado)} normas processadas.")
                        
                        st.dataframe(df_resultado)
                        
                        excel_para_download = to_excel(df_resultado)
                        st.download_button(
                            label="📥 Baixar Relatório em Excel",
                            data=excel_para_download,
                            file_name="Relatorio_de_Normas.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )