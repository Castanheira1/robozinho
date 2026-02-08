import pandas as pd
import time
import os
import re
from datetime import datetime

# ==============================================================
# CONFIGURAÇÃO
# ==============================================================
API_KEY = "674069786c98bc8cac93071ecf5236ea413b0b2a2f653b27590eba9dbe8039e2"

# Caminhos (Não alterei)
ARQUIVO_ENTRADA = r"C:\Users\Derlei\Desktop\atulizar_precos\Planilha_Precos_Materiais-3.xlsx"
ARQUIVO_SAIDA = r"C:\Users\Derlei\Desktop\atulizar_precos\Planilha_Precos_API_Final.xlsx"
# ==============================================================

# --- BLOCO DE CORREÇÃO DE BIBLIOTECA (HÍBRIDO) ---
try:
    # Tenta importar do jeito antigo (google-search-results)
    from serpapi import GoogleSearch
    MODO_BIBLIOTECA = "ANTIGA"
except ImportError:
    # Se falhar, usa o jeito novo (serpapi)
    import serpapi
    MODO_BIBLIOTECA = "NOVA"
# -------------------------------------------------

def limpar_preco(texto):
    if not texto: return None
    texto = str(texto).replace("R$", "").replace(" ", "").replace("\xa0", "")
    try:
        match = re.search(r"(\d{1,3}(?:\.\d{3})*),(\d{2})", texto)
        if match:
            return float(match.group(0).replace(".", "").replace(",", "."))
        match = re.search(r"[\d,\.]+", texto)
        if match:
            return float(match.group(0).replace(".", "").replace(",", "."))
    except: pass
    return None

def buscar_preco_api(produto, unidade):
    # Parâmetros padrão para ambas as versões
    params = {
        "engine": "google_shopping",
        "q": f"{produto} {unidade}",
        "gl": "br",
        "hl": "pt-br",
        "api_key": API_KEY,
        "num": 1
    }

    try:
        # DETECTA QUAL COMANDO USAR
        if MODO_BIBLIOTECA == "ANTIGA":
            search = GoogleSearch(params)
            results = search.get_dict()
        else:
            # Modo Nova Biblioteca
            results = serpapi.search(params)
            # Converte para dicionário se necessário
            if hasattr(results, 'as_dict'):
                results = results.as_dict()
            elif hasattr(results, 'data'):
                results = results.data

        # Processamento igual para os dois
        if "shopping_results" in results and len(results["shopping_results"]) > 0:
            item = results["shopping_results"][0]
            preco = limpar_preco(item.get("price", ""))
            
            if preco and preco >= 1.0:
                return {
                    "preco": preco, 
                    "loja": item.get("source", "Google"), 
                    "link": item.get("link", ""), 
                    "status": "SUCESSO"
                }
        return {"preco": None, "status": "NAO_ENCONTRADO", "loja": "", "link": ""}

    except Exception as e:
        return {"preco": None, "status": f"ERRO: {str(e)[:50]}", "loja": "", "link": ""}

def main():
    print(f"🚀 Iniciando busca... (Modo detectado: {MODO_BIBLIOTECA})")
    
    if not os.path.exists(ARQUIVO_ENTRADA):
        print(f"❌ Arquivo não encontrado: {ARQUIVO_ENTRADA}")
        return
    
    try:
        df = pd.read_excel(ARQUIVO_ENTRADA)
    except Exception as e:
        print(f"❌ Erro ao ler Excel: {e}")
        return

    for col in ['PRECO_NOVO', 'LOJA_ENCONTRADA', 'LINK', 'STATUS_API', 'DATA_BUSCA']:
        if col not in df.columns: df[col] = ''
    
    total = len(df)
    
    for idx, row in df.iterrows():
        if pd.notna(df.at[idx, 'PRECO_NOVO']) and df.at[idx, 'PRECO_NOVO'] != '':
            continue

        produto = str(row['DESCRIÇÃO MATERIAL']).strip()
        if produto.lower() in ['nan', '', 'none']: continue
        
        unidade = str(row['Unidade']).strip() if pd.notna(row['Unidade']) else "un"
        
        print(f"[{idx+1}/{total}] {produto[:30]}...", end=" ")
        
        res = buscar_preco_api(produto, unidade)
        
        df.at[idx, 'PRECO_NOVO'] = res['preco']
        df.at[idx, 'LOJA_ENCONTRADA'] = res['loja']
        df.at[idx, 'LINK'] = res['link']
        df.at[idx, 'STATUS_API'] = res['status']
        df.at[idx, 'DATA_BUSCA'] = datetime.now().strftime("%d/%m/%Y %H:%M")
        
        print(f"-> R$ {res['preco']}" if res['status'] == "SUCESSO" else f"-> {res['status']}")
        
        if (idx + 1) % 5 == 0: 
            df.to_excel(ARQUIVO_SAIDA, index=False)
        
        time.sleep(0.5)

    df.to_excel(ARQUIVO_SAIDA, index=False)
    print(f"\n✅ CONCLUÍDO! Resultados em: {ARQUIVO_SAIDA}")

if __name__ == "__main__":
    main()
