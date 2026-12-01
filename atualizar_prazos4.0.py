import os
import re
import pdfplumber
import openpyxl
import pytesseract

# --- CONFIGURAÇÕES ---
ARQUIVO_EXCEL = "(COPIA DE SEGURANÇA) CONTROLE DOS PRAZOS DE ANÁLISE_CCTAB_2025.xlsx"
PASTA_PDFS = "arquivos_dou"
NOME_COLUNA_EXPEDIENTE = "EXPEDIENTE"
NOME_COLUNA_DATA_PUB = "DATA DE PUBLICAÇÃO"

# Se o Tesseract não estiver no PATH do Windows, descomente e ajuste o caminho abaixo:
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# Lista exata das abas monitoradas (com e sem acento por segurança)
ABAS_ALVO = ["MÁRCIA", "PATRÍCIA", "THAÍLA", "CLEICI", "MARCIA", "PATRICIA", "THAILA"]

# Mapa de meses para conversão
MESES = {
    'janeiro': '01', 'fevereiro': '02', 'março': '03', 'marco': '03',
    'abril': '04', 'maio': '05', 'junho': '06', 'julho': '07',
    'agosto': '08', 'setembro': '09', 'outubro': '10',
    'novembro': '11', 'dezembro': '12'
}

def limpar_expediente(texto):
    """Remove espaços e caracteres estranhos para garantir o match"""
    if texto is None:
        return ""
    return str(texto).replace(" ", "").strip()

def extrair_data_publicacao(texto_completo):
    """
    Identifica a data de publicação testando múltiplos modelos de PDF:
    - Modelo 1: Extrato Diário ('Brasília... 2 de janeiro de 2026')
    - Modelo 2: Página Oficial DOU ('Nº 224, segunda-feira, 30 de novembro de 2026')
    - Modelo 3 (Fallback): Código de autenticidade do DOU ('código 051520261130...')
    """
    # Modelo 1: Extrato Diário
    match_m1 = re.search(
        r'Bras[íi]lia.*?(\d{1,2})\s+de\s+([a-zA-ZçÇ]+)\s+de\s+(\d{4})',
        texto_completo,
        re.IGNORECASE
    )
    if match_m1:
        dia, mes_extenso, ano = match_m1.groups()
        mes_num = MESES.get(mes_extenso.lower())
        if mes_num:
            return f"{int(dia):02d}/{mes_num}/{ano}", "Extrato Diário"

    # Modelo 2: Página Oficial do DOU
    match_m2 = re.search(
        r'N[º°o]\s*\d+\s*,\s*[a-zA-ZçÇ-]+\s*,\s*(\d{1,2})\s+de\s+([a-zA-ZçÇ]+)\s+de\s+(\d{4})',
        texto_completo,
        re.IGNORECASE
    )
    if match_m2:
        dia, mes_extenso, ano = match_m2.groups()
        mes_num = MESES.get(mes_extenso.lower())
        if mes_num:
            return f"{int(dia):02d}/{mes_num}/{ano}", "Página Oficial DOU"

    # Modelo 3 (Fallback): Código de autenticidade no rodapé (ex: 05152026113000157)
    match_m3 = re.search(
        r'c[óo]digo\s+\d{4}(\d{4})(\d{2})(\d{2})\d+',
        texto_completo,
        re.IGNORECASE
    )
    if match_m3:
        ano, mes_num, dia = match_m3.groups()
        return f"{dia}/{mes_num}/{ano}", "Código Autenticidade DOU"

    return None, None

def extrair_texto_com_ocr(pdf, nome_arquivo):
    """Fallback: renderiza as páginas como imagem e extrai texto via Tesseract OCR"""
    print(f"  [OCR] '{nome_arquivo}' é PDF imagem. Lendo com OCR (pode levar alguns segundos)...")
    texto_ocr = ""
    try:
        for i, page in enumerate(pdf.pages):
            imagem = page.to_image(resolution=300).original
            texto_pagina = pytesseract.image_to_string(imagem, lang='por')
            if texto_pagina:
                texto_ocr += texto_pagina + "\n"
    except Exception as e:
        print(f"  [ERRO OCR] Falha ao executar OCR em '{nome_arquivo}': {e}")
        return ""
    return texto_ocr

def extrair_dados_pdf(caminho_pdf):
    texto_completo = ""
    expedientes = set()
    nome_arquivo = os.path.basename(caminho_pdf)
    usou_ocr = False

    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            # Tentativa 1: Extração normal de texto
            for page in pdf.pages:
                texto_pagina = page.extract_text()
                if texto_pagina:
                    texto_completo += texto_pagina + "\n"

            # Tentativa 2: Fallback para OCR se não houver texto selecionável
            if not texto_completo.strip():
                texto_completo = extrair_texto_com_ocr(pdf, nome_arquivo)
                usou_ocr = True
    except Exception as e:
        print(f"  [ERRO] Falha ao ler '{nome_arquivo}': {e}")
        return None, set()

    if not texto_completo.strip():
        print(f"  [AVISO] Não foi possível extrair texto de '{nome_arquivo}'.")
        return None, set()

    # 1. BUSCAR DATA (Múltiplos Modelos)
    data_encontrada, modelo = extrair_data_publicacao(texto_completo)
    tag_ocr = " + OCR" if usou_ocr else ""
    if data_encontrada:
        print(f"  [OK] '{nome_arquivo}' -> Data: {data_encontrada} (Modelo: {modelo}{tag_ocr})")
    else:
        print(f"  [AVISO] Data de publicação não identificada em '{nome_arquivo}'.")

    # 2. BUSCAR EXPEDIENTES (Padrão: 7 dígitos / 2 dígitos - 1 dígito)
    matches = re.findall(r'(\d{7}\s*/\s*\d{2}\s*-\s*\d)', texto_completo)
    for m in matches:
        expedientes.add(limpar_expediente(m))

    return data_encontrada, expedientes

def main():
    print("=" * 70)
    print(" ATUALIZADOR DE PRAZOS (EXCEL) - MULTI-MODELOS + OCR ".center(70))
    print("=" * 70 + "\n")

    if not os.path.exists(PASTA_PDFS):
        print(f"ERRO: Pasta '{PASTA_PDFS}' não encontrada.")
        return

    # 1. Mapear dados dos PDFs
    print("1. Lendo os arquivos PDF e extraindo as datas de publicação...")
    mapa_expediente_data = {}
    arquivos_pdf = [f for f in os.listdir(PASTA_PDFS) if f.lower().endswith('.pdf')]
    
    if not arquivos_pdf:
        print("Nenhum PDF encontrado na pasta.")
        return

    for arq in arquivos_pdf:
        caminho = os.path.join(PASTA_PDFS, arq)
        data, lista_exps = extrair_dados_pdf(caminho)
        if data:
            for exp in lista_exps:
                mapa_expediente_data[exp] = data
    
    if not mapa_expediente_data:
        print("\nNenhum dado extraído dos PDFs. Encerrando.")
        return

    # 2. Atualizar o Excel mantendo fórmulas
    print(f"\n2. Atualizando o arquivo Excel: {ARQUIVO_EXCEL}")
    print("-" * 70)
    
    try:
        wb = openpyxl.load_workbook(ARQUIVO_EXCEL)
        total_atualizados = 0

        for sheet in wb.worksheets:
            if sheet.title.strip().upper() not in ABAS_ALVO:
                continue
                
            col_exp_index = None
            col_data_index = None
            
            for cell in sheet[1]: 
                if cell.value and str(cell.value).strip() == NOME_COLUNA_EXPEDIENTE:
                    col_exp_index = cell.column
                elif cell.value and str(cell.value).strip() == NOME_COLUNA_DATA_PUB:
                    col_data_index = cell.column
            
            if col_exp_index and col_data_index:
                for row in sheet.iter_rows(min_row=2):
                    cell_exp = row[col_exp_index - 1]
                    cell_data = row[col_data_index - 1]
                    
                    valor_exp = limpar_expediente(cell_exp.value)
                    
                    if valor_exp in mapa_expediente_data:
                        if not cell_data.value:
                            nova_data = mapa_expediente_data[valor_exp]
                            cell_data.value = nova_data
                            
                            linha_atual = cell_exp.row
                            nome_aba = sheet.title
                            print(f"> o expediente {valor_exp} linha {linha_atual} teve sua data de publicação atualizada para {nova_data} na aba {nome_aba}")
                            
                            total_atualizados += 1

        print("-" * 70)
        
        if total_atualizados > 0:
            wb.save("CONTROLE_ATUALIZADO_COM_FORMULAS.xlsx")
            print(f"SUCESSO! {total_atualizados} linhas foram atualizadas.")
            print("Arquivo salvo como: CONTROLE_ATUALIZADO_COM_FORMULAS.xlsx")
        else:
            print("Nenhum expediente novo precisava de atualização na planilha.")

    except Exception as e:
        print(f"Erro crítico no Excel: {e}")

if __name__ == "__main__":
    main()