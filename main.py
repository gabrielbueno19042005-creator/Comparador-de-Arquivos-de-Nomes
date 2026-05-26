import pandas as pd
import pdfplumber
import re
import unicodedata
from fpdf import FPDF
from datetime import datetime
import os

# --- CONFIGURAÇÕES DE CAMINHOS ---
CAMINHO_EXCEL = r"local"
CAMINHO_PDF_NOMES = r"local"
ARQUIVO_SAIDA_PDF = "Relatorio_Auditoria_Final.pdf"

def normalizar(texto):
    """Limpa o texto para garantir uma comparação idêntica entre as fontes."""
    if not texto or pd.isna(texto): return ""
    
    # 1. Remove turnos, versões e categorias que devem ser ignoradas
    padrao_exclusao = r'\b(manha|noite|intermediaria|semestral|v1|v2|ead|presencial|Metodologia da Pesquisa e do Trabalho Acadêmico|Fenômeno dos Transportes|Estágio Supervisionado|Projeto Integrador Extensionista I|Projeto Integrador Extensionista II|Projeto Integrador Extensionista III||Trabalho de Conclusão de Curso I|Práticas Pedagógicas II|Práticas Educativas I|estagio|estagios|pratica|praticas|tcc|trabalho de conclusao de curso)\b'
    texto = re.sub(padrao_exclusao, '', str(texto), flags=re.IGNORECASE)
    
    # 2. Remove prefixos técnicos do PDF 
    texto = re.sub(r'/', '', texto)
    
    # 3. Remove pontuações (vírgulas, pontos, hifens) e extensões
    texto = texto.replace('.pdf', '')
    texto = re.sub(r'[,\.\-]', ' ', texto)
    
    # 4. Remove acentos e converte para minúsculo
    texto = ''.join(c for c in unicodedata.normalize('NFD', texto) 
                  if unicodedata.category(c) != 'Mn').lower()
    
    return " ".join(texto.split())

# --- 1. LEITURA DO EXCEL (Abordagem de Matriz Total) ---
print("Carregando Cronograma Excel...")
try:
    # Lemos sem cabeçalho para garantir que nenhuma linha seja ignorada
    df_bruto = pd.read_excel(CAMINHO_EXCEL, header=None)
    
    materias_no_excel = []
    # Varre cada linha e cada coluna em busca de texto
    for index, linha in df_bruto.iterrows():
        for celula in linha:
            if pd.notna(celula):
                materias_no_excel.append(normalizar(str(celula)))
    
    set_excel = set(materias_no_excel)
    print(f"-> {len(set_excel)} termos únicos identificados no Cronograma.")
except Exception as e:
    print(f"Erro ao abrir o Excel: {e}")
    exit()

# --- 2. LEITURA DO PDF DE DISCIPLINAS ---
print("Lendo nomes oficiais do PDF...")
disciplinas_pdf = {} 

with pdfplumber.open(CAMINHO_PDF_NOMES) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if texto:
            for linha in texto.split('\n'):
                nome_norm = normalizar(linha)
                
                # Filtra apenas linhas que sejam nomes de disciplinas válidos
                if len(nome_norm) > 4 and "pagina" not in nome_norm and ".rdl" not in nome_norm:
                    # Limpa o para o nome de exibição no relatório
                    nome_exibicao = re.sub(r'/', '', linha).strip()
                    disciplinas_pdf[nome_norm] = nome_exibicao

# --- 3. COMPARAÇÃO INTELIGENTE ---
faltantes = []
for nome_pdf_norm, nome_pdf_orig in disciplinas_pdf.items():
    # Verifica match exato no set
    if nome_pdf_norm not in set_excel:
        # Se não achou exato, tenta o 'Contains' (um dentro do outro)
        encontrou = any(nome_pdf_norm in item_ex or item_ex in nome_pdf_norm for item_ex in set_excel)
        if not encontrou:
            faltantes.append(nome_pdf_orig)

# Remove duplicatas e ordena alfabeticamente
faltantes = sorted(list(set(faltantes)))

# --- 4. GERAÇÃO DO RELATÓRIO PDF ---
print("Gerando relatório PDF final...")
pdf_rep = FPDF()
pdf_rep.add_page()

# Título e Cabeçalho
pdf_rep.set_font("Arial", 'B', 16)
pdf_rep.cell(190, 10, "Relatorio de Auditoria: PDF vs Cronograma Excel", ln=True, align='C')
pdf_rep.set_font("Arial", '', 10)
pdf_rep.cell(190, 7, f"Data da Auditoria: {datetime.now().strftime('%d/%m/%Y %H:%M')}", ln=True, align='C')
pdf_rep.ln(10)

# Tabela de Resumo Estatístico
pdf_rep.set_fill_color(240, 240, 240)
pdf_rep.set_font("Arial", 'B', 12)
pdf_rep.cell(140, 10, "Categoria Analisada", border=1, fill=True)
pdf_rep.cell(50, 10, "Quantidade", border=1, fill=True, ln=True, align='C')

pdf_rep.set_font("Arial", '', 12)
pdf_rep.cell(140, 10, "Disciplinas totais no PDF de Nomes", border=1)
pdf_rep.cell(50, 10, str(len(disciplinas_pdf)), border=1, ln=True, align='C')

pdf_rep.cell(140, 10, "Itens identificados no Cronograma Excel", border=1)
pdf_rep.cell(50, 10, str(len(set_excel)), border=1, ln=True, align='C')

pdf_rep.set_text_color(200, 0, 0)
pdf_rep.set_font("Arial", 'B', 12)
pdf_rep.cell(140, 10, "Disciplinas ausentes no Cronograma", border=1)
pdf_rep.cell(50, 10, str(len(faltantes)), border=1, ln=True, align='C')

# Lista de Faltantes
pdf_rep.set_text_color(0, 0, 0)
pdf_rep.ln(10)
pdf_rep.set_font("Arial", 'B', 14)
pdf_rep.cell(190, 10, "Disciplinas Pendentes no Excel:", ln=True)
pdf_rep.set_font("Arial", '', 10)

if not faltantes:
    pdf_rep.set_text_color(0, 150, 0)
    pdf_rep.cell(190, 10, "PARABENS! O cronograma no Excel esta completo.", ln=True)
else:
    for i, nome in enumerate(faltantes, 1):
        pdf_rep.multi_cell(190, 7, f"{i}. {nome}", border='B')

pdf_rep.output(ARQUIVO_SAIDA_PDF)
print(f"\nConcluido! Relatorio gerado com sucesso: {ARQUIVO_SAIDA_PDF}")