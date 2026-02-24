import pdfplumber
import pandas as pd
import re
import os
import sys

PASTA_ENTRADA = "pdfs_para_processar"
PASTA_SAIDA = "resultados_excel"

def inicializar_pastas():
    """Cria os diretórios de entrada e saída, se não existirem."""
    os.makedirs(PASTA_ENTRADA, exist_ok=True)
    os.makedirs(PASTA_SAIDA, exist_ok=True)

def limpar_valor(valor_str: str) -> float:
    """Converte a string de moeda brasileira para float do Python."""
    if not valor_str:
        return 0.0
    
    valor_limpo = valor_str.replace('.', '').replace(',', '.')
    try:
        return float(valor_limpo)
    except ValueError:
        return 0.0

def formatar_planilha(caminho_saida: str, df: pd.DataFrame):
    """Aplica formatação visual e filtros no arquivo Excel usando XlsxWriter."""
    writer = pd.ExcelWriter(caminho_saida, engine='xlsxwriter')
    df.to_excel(writer, index=False, sheet_name='Repasse')

    workbook = writer.book
    worksheet = writer.sheets['Repasse']

    formato_cabecalho = workbook.add_format({
        'bold': True,
        'bg_color': '#D8E4BC', 
        'border': 1
    })
    formato_moeda = workbook.add_format({'num_format': 'R$ #,##0.00'})


    for col_num, value in enumerate(df.columns.values):
        worksheet.write(0, col_num, value, formato_cabecalho)
    
    worksheet.autofilter(0, 0, len(df), len(df.columns) - 1)


    for i, col in enumerate(df.columns):
        tamanho_maximo = max(df[col].astype(str).map(len).max(), len(col)) + 2
        
        if col in ["Apresentado", "Retenção", "Saldo"]:
            worksheet.set_column(i, i, tamanho_maximo, formato_moeda)
        else:
            worksheet.set_column(i, i, tamanho_maximo)

    writer.close()

def extrair_dados_pdf(caminho_pdf: str, nome_arquivo: str):
    """Extrai os dados de faturamento do PDF e gera o Excel formatado."""
    dados_finais = []
    

    meta = {
        "hospital": "", "competencia": "", "medico": "", "crm": "", 
        "convenio": "", "fatura": "", "paciente": "", "data_atend": ""
    }

    print(f"[\u23f3] Processando: {nome_arquivo}...")

    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            for pagina in pdf.pages:
                texto = pagina.extract_text()
                if not texto:
                    continue
                
                linhas = texto.split('\n')
                
                for idx, linha in enumerate(linhas):

                    if "MES" in linha and "-" in linha:
                        m = re.search(r"MES\s+(\d{2}/\d{4})\s+-\s+(.*)", linha)
                        if m:
                            meta["competencia"] = m.group(1)
                            meta["hospital"] = m.group(2).strip()


                    elif "Prestador:" in linha:
                        m_medico = re.search(r"Prestador:\s+\d+\s+-\s+(.*?)\s+CRM:", linha)
                        if m_medico: 
                            meta["medico"] = m_medico.group(1).strip()
                        m_crm = re.search(r"CRM:\s+(\d+)", linha)
                        if m_crm: 
                            meta["crm"] = m_crm.group(1)


                    elif "Convênio:" in linha: 
                        meta["convenio"] = linha.split("Convênio:")[1].strip()


                    elif "Fatura:" in linha and "Paciente:" in linha:
                        f_match = re.search(r"Fatura:\s+(\d+)", linha)
                        p_match = re.search(r"Paciente:\s+(.*?)\s+Data Atend", linha)
                        d_match = re.search(r"Data Atend.:\s+(\d{2}/\d{2}/\d{4})", linha)
                        
                        if f_match: meta["fatura"] = f_match.group(1)
                        if p_match: meta["paciente"] = p_match.group(1).strip()
                        if d_match: meta["data_atend"] = d_match.group(1)


                    elif linha.startswith("FATU"):
                        valores = re.findall(r"([\d.]*,\d{2})", linha)
                        partes_iniciais = re.search(r"FATU\s+(\d+)\s+(.*?)\s+(\d{2}/\d{2}/\d{2})\s+(\d{8})\s+(.*)", linha)
                        
                        if partes_iniciais and len(valores) >= 3:
                            centro_custo = partes_iniciais.group(2).strip()
                            data_proc = partes_iniciais.group(3)
                            cod_proc = partes_iniciais.group(4)
                            descricao = partes_iniciais.group(5).split(valores[-3])[0].strip()


                            offset = 1
                            while idx + offset < len(linhas):
                                prox = linhas[idx + offset]
                                if any(p in prox for p in ["FATU", "Fatura:", "Total", "Página", "---", "RESUMO"]): 
                                    break
                                if prox.strip(): 
                                    descricao += " " + prox.strip()
                                offset += 1

                            dados_finais.append({
                                "Hospital": meta["hospital"],
                                "Competência": meta["competencia"],
                                "Médico": meta["medico"],
                                "CRM": meta["crm"],
                                "Convênio": meta["convenio"],
                                "Fatura": meta["fatura"],
                                "Paciente": meta["paciente"],
                                "Data Atend.": meta["data_atend"],
                                "Cod CC": partes_iniciais.group(1),
                                "Centro de Custo": centro_custo,
                                "Data Proc.": data_proc,
                                "Cód. Proc.": cod_proc,
                                "Descrição": descricao,
                                "Apresentado": limpar_valor(valores[-3]),
                                "Retenção": limpar_valor(valores[-2]),
                                "Saldo": limpar_valor(valores[-1])
                            })

        if dados_finais:
            df = pd.DataFrame(dados_finais)
            nome_saida = os.path.join(PASTA_SAIDA, nome_arquivo.replace(".pdf", ".xlsx"))
            formatar_planilha(nome_saida, df)
            print(f" [\u2705] Sucesso! Gerado: {nome_saida}")
        else:
            print(f" [\u26a0\ufe0f] Aviso: Nenhum dado extraído de {nome_arquivo}")

    except Exception as e:
        print(f" [\u274c] Erro ao processar {nome_arquivo}: {e}")

def main():
    inicializar_pastas()
    arquivos = [f for f in os.listdir(PASTA_ENTRADA) if f.lower().endswith(".pdf")]
    
    if not arquivos:
        print(f"Nenhum PDF encontrado. Coloque os arquivos na pasta '{PASTA_ENTRADA}' e tente novamente.")
        sys.exit(0)
        
    for arq in arquivos:
        extrair_dados_pdf(os.path.join(PASTA_ENTRADA, arq), arq)

if __name__ == "__main__":
    main()
