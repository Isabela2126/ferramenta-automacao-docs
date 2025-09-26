#ATUALIZAR DATAS NO WORD

import docx
import os
import sys
from docx.shared import Pt # Importa a função para definir o tamanho da fonte

def atualizar_datas_word_em_lote(caminho_arquivo_entrada):
    """Pede as datas uma única vez e atualiza todas as linhas de normas, pulando os títulos."""
    print("\n--- Atualização de Datas em Lote ---")
    print("As datas que você digitar agora serão aplicadas a TODAS as linhas de normas do documento.")
    
    nova_data_col4 = input("  > Digite a nova 'Última Data de Verificação' para todas as normas: ")
    nova_data_col5 = input("  > Digite a nova 'Próxima Data de Verificação' para todas as normas: ")

    if not nova_data_col4 and not nova_data_col5:
        print("\nNenhuma data foi inserida. A atualização foi cancelada.")
        return

    try:
        documento = docx.Document(caminho_arquivo_entrada)
        print("\nAtualizando o documento com as novas datas... Aguarde.")

        for tabela in documento.tables:
            for i, linha in enumerate(tabela.rows):
                if i < 2: continue
                
                texto_celula_1 = linha.cells[0].text.strip()
                
                # Lógica para pular títulos e linhas vazias
                prefixos_validos = ('NBR', 'ISO', 'Lei', 'Resolução', 'Decreto')
                if not texto_celula_1 or not any(prefixo in texto_celula_1 for prefixo in prefixos_validos):
                    continue 

                # Se a linha for válida, atualiza as datas
                if nova_data_col4:
                    p = linha.cells[3].paragraphs[0]; p.clear()
                    run = p.add_run(nova_data_col4)
                    run.font.name = 'Aptos Light'
                    # --- AJUSTE FINAL: Alterando o tamanho da fonte para 10 ---
                    run.font.size = Pt(10)

                if nova_data_col5:
                    p = linha.cells[4].paragraphs[0]; p.clear()
                    run = p.add_run(nova_data_col5)
                    run.font.name = 'Aptos Light'
                    # --- AJUSTE FINAL: Alterando o tamanho da fonte para 10 ---
                    run.font.size = Pt(10)
        
        caminho_saida_word = "PQ 03 Anexo III - Lista Mestra de Documentos de Origem Externa .docx"
        documento.save(caminho_saida_word)

        print("\n" + "="*50)
        print("SUCESSO! Documento Word atualizado.")
        print(f"O novo arquivo foi salvo como '{caminho_saida_word}' na mesma pasta.")
        print("="*50)

    except Exception as e:
        print(f"\nERRO AO ATUALIZAR O ARQUIVO WORD: {e}")


# --- Execução Principal ---
if __name__ == "__main__":
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
    except NameError:
        script_dir = os.getcwd()

    word_filename = 'PQ 03 Anexo III - Lista Mestra de Documentos de Origem Externa 095.docx'
    arquivo_word = os.path.join(script_dir, word_filename)
    
    if not os.path.exists(arquivo_word):
        print(f"ERRO FATAL: Arquivo Word não encontrado em '{arquivo_word}'")
        sys.exit()

    prosseguir = input("Deseja iniciar a atualização das datas no arquivo Word? (S/N): ").strip().upper()

    if prosseguir == 'S':
        atualizar_datas_word_em_lote(arquivo_word)
    else:
        print("\nOk, a atualização de datas foi cancelada.")