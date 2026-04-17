import pandas as pd


caminho_arquivo = 'Manutenção Predial (PAMP).xlsx'
coluna_id = 'Título' 

try:
    excel_file = pd.ExcelFile(caminho_arquivo)
    abas = excel_file.sheet_names
    print(f"Abas encontradas: {abas}")

    
    df_final = excel_file.parse(abas[0])
    
    
    df_final[coluna_id] = df_final[coluna_id].astype(str).str.strip()

    
    for i in range(1, len(abas)):
        nome_aba = abas[i]
        print(f"Processando aba: {nome_aba}...")
        
        df_proxima = excel_file.parse(nome_aba)
        
        
        if coluna_id in df_proxima.columns:
            df_proxima[coluna_id] = df_proxima[coluna_id].astype(str).str.strip()
            
            # Faz a junção (Merge)
            df_final = pd.merge(df_final, df_proxima, on=coluna_id, how='outer', suffixes=('', f'_{nome_aba}'))
        else:
            print(f"Aviso: Coluna '{coluna_id}' não encontrada na aba {nome_aba}. Pulando...")

   
    arquivo_saida = 'Gestao.xlsx'
    df_final.to_excel(arquivo_saida, index=False)
    print(f"\n✅ Sucesso! Arquivo gerado: {arquivo_saida}")

except Exception as e:
    print(f"\n❌ Ocorreu um erro: {e}")

