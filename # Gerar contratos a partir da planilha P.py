# Gerar contratos a partir da planilha PLANILHA_COMITÊ_2024.xlsx (Nome, CPF, RG, Rua)
import pandas as pd  # type: ignore[reportMissingModuleSource]
from docx import Document  # type: ignore[reportMissingImports]
from docx.shared import Pt  # type: ignore[reportMissingImports]
from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore[reportMissingImports]
import os
import sys
import re
from pathlib import Path
from docx2pdf import convert  # type: ignore[reportMissingImports]
from tqdm import tqdm  # progress bar for overall batch
import io
import contextlib


def _replace_docx_placeholders(doc: Document, mapping: dict):
    """Replace placeholders in a Document object in paragraphs and tables.

    Placeholders are literal strings like '{{NOME}}' in the template.
    """
    # Paragraphs
    for p in doc.paragraphs:
        for key, val in mapping.items():
            if key in p.text:
                for run in p.runs:
                    if key in run.text:
                        run.text = run.text.replace(key, val)

    # Tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for key, val in mapping.items():
                        if key in p.text:
                            for run in p.runs:
                                if key in run.text:
                                    run.text = run.text.replace(key, val)


def _replace_known_sample_names(doc: Document, real_name: str):
    """Replace known sample names (case-insensitive) that may be present in the template.

    This helps when the template contains an example name like 'Fabricia Costa Oliveira'.
    """
    patterns = [r"fabricia costa oliveira", r"fabricia"]
    for p in doc.paragraphs:
        for run in p.runs:
            text = run.text
            for pat in patterns:
                text = re.sub(pat, real_name, text, flags=re.IGNORECASE)
            if text != run.text:
                run.text = text

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        text = run.text
                        for pat in patterns:
                            text = re.sub(pat, real_name, text, flags=re.IGNORECASE)
                        if text != run.text:
                            run.text = text


def _replace_sample_contact_info(doc: Document, cpf: str, rg: str, endereco: str):
    """Replace common sample CPF, RG and address patterns in the document with provided values.

    This uses conservative regexes to only match typical CPF/RG formats and lines that start with labels.
    """
    cpf = cpf or ""
    rg = rg or ""
    endereco = endereco or ""

    cpf_label_re = re.compile(r"(CPF\s*[:\-]?\s*)([0-9\.\-\s]+)", flags=re.IGNORECASE)
    rg_label_re = re.compile(r"(RG\s*[:\-]?\s*)([0-9\.\-\sA-Za-z]+)", flags=re.IGNORECASE)
    endereco_label_re = re.compile(r"(ENDERE[ÇC]O\s*[:\-]?\s*)(.+)", flags=re.IGNORECASE)

    def _replace_in_text(text: str) -> str:
        new = text
        if cpf:
            new = cpf_label_re.sub(lambda m: m.group(1) + cpf, new)
            # also replace bare CPF-like numbers (nnn.nnn.nnn-nn)
            new = re.sub(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b", cpf, new)
            new = re.sub(r"\b\d{11}\b", cpf, new)
        if rg:
            new = rg_label_re.sub(lambda m: m.group(1) + rg, new)
            new = re.sub(r"\b\d{7,9}\b", rg, new)
        if endereco:
            new = endereco_label_re.sub(lambda m: m.group(1) + endereco, new)
            # replace very common sample address phrases
            new = re.sub(r"Rua Exemplo(?:,.*)?", endereco, new, flags=re.IGNORECASE)
        return new

    for p in doc.paragraphs:
        for run in p.runs:
            new_text = _replace_in_text(run.text)
            if new_text != run.text:
                run.text = new_text

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        new_text = _replace_in_text(run.text)
                        if new_text != run.text:
                            run.text = new_text


BASE_DIR = Path(r"C:\Users\admin\Documents\Comite 2025")

# Caminho do modelo de contrato (template) - arquivo .docx
modelo_docx = BASE_DIR / "modelo_contrato.docx"

# Caminho da planilha
nova_planilha = BASE_DIR / "PLANILHA_COMITÊ_2024.xlsx"

# Diretório de saída
output_dir = BASE_DIR

# Convert Path to string where needed (and normalize)
modelo_docx = str(modelo_docx.resolve())
nova_planilha = str(nova_planilha.resolve())
output_dir = str(Path(output_dir).resolve())

# Verificações básicas de existência
if not os.path.isfile(modelo_docx):
    # Tentar localizar um modelo alternativo na pasta BASE_DIR
    print(f"⚠️ Modelo especificado não encontrado: {modelo_docx}")
    candidates = [str(p) for p in Path(BASE_DIR).glob('*.docx')]
    # Excluir o próprio script se estiver listado
    script_name = Path(__file__).name
    candidates = [c for c in candidates if Path(c).name != script_name]
    if not candidates:
        print("❌ Nenhum arquivo .docx encontrado na pasta do projeto. Coloque 'modelo_contrato.docx' ou outro .docx na pasta 'Comite 2025'.")
        sys.exit(1)

    # Preferir arquivos que contenham 'modelo' no nome (case-insensitive)
    modelo_candidates = [c for c in candidates if 'modelo' in Path(c).name.lower()]
    if modelo_candidates:
        chosen = modelo_candidates[0]
    else:
        # Caso não haja 'modelo', escolher o primeiro .docx disponível
        chosen = candidates[0]

    print(f"➡️ Usando arquivo .docx alternativo como modelo: {chosen}")
    modelo_docx = os.path.normpath(chosen)

if not os.path.isfile(nova_planilha):
    print(f"❌ Planilha não encontrada: {nova_planilha}")
    print("Verifique o caminho do arquivo 'PLANILHA_COMITÊ_2024.xlsx' dentro da pasta 'Comite 2025'.")
    sys.exit(1)

# Garantir que o diretório de saída exista
os.makedirs(output_dir, exist_ok=True)

# Dados fixos do contratante
nome_contratante = "JOSÉ JUAREZ DIÓGENES TAVARES"
cnpj_contratante = "56.800.382/0001-92"


# Função para adicionar o recibo em formato de tabela
def adicionar_recibo(document, receipt_num, nome_contratante, cnpj_contratante, nome_contratado, cpf_contratado, endereco_contratado):
    # Criar tabela com cabeçalho do recibo
    table = document.add_table(rows=2, cols=2)
    # Tentar aplicar estilo 'Table Grid' se existir no modelo; caso contrário, ignorar
    try:
        table.style = "Table Grid"  # deixa com borda igual ao Word
    except Exception:
        pass

    # Linha 1: Cabeçalho (RECIBO Nº e Valor)
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = f"RECIBO Nº {receipt_num:03d}"
    hdr_cells[1].text = "Valor R$ 400,00"

    for i, cell in enumerate(hdr_cells):
        for p in cell.paragraphs:
            run = p.runs[0]
            run.bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Linha 2: Corpo do recibo em única célula mesclada
    body_cell = table.cell(1, 0)
    body_cell.merge(table.cell(1, 1))  # Mesclar as 2 colunas da segunda linha

    corpo = f"""
Recebi(emos) de {nome_contratante} - {cnpj_contratante}
A importância de Quatrocentos Reais_____________________________________.
Referente a Prestação de serviço durante período eleitoral___________________________________________________.

Por ser verdade, firmo o presente.

Iracema, CE, ___ de outubro de 2024.

Assinatura do emitente: ________________________________________________.

Nome do emitente: {nome_contratado}
Endereço: {endereco_contratado}

CPF: {cpf_contratado}
"""
    p = body_cell.paragraphs[0]
    run = p.add_run(corpo)
    try:
        run.font.size = Pt(12)
    except Exception:
        pass
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT


# Função para gerar contrato + recibo
def gerar_contrato_novo(row, receipt_num):
    # Helper to fetch a field from a pandas Series or a dict safely
    def get_field(r, key):
        try:
            # dict-like
            if hasattr(r, 'get'):
                val = r.get(key, None)
            else:
                val = r[key]
        except Exception:
            try:
                val = r.get(key, None)
            except Exception:
                val = None
        return val

    raw_nome = get_field(row, "NOME")
    raw_cpf = get_field(row, "CPF")
    raw_rg = get_field(row, "RG")
    raw_rua = get_field(row, "RUA")

    nome = str(raw_nome).strip() if not pd.isna(raw_nome) and raw_nome is not None and str(raw_nome).strip() else "SEM_NOME"
    cpf = str(raw_cpf).strip() if not pd.isna(raw_cpf) and raw_cpf is not None else ""
    rg = str(raw_rg).strip() if not pd.isna(raw_rg) and raw_rg is not None else ""
    rua = str(raw_rua).strip() if not pd.isna(raw_rua) and raw_rua is not None else ""

    endereco_completo = f"{rua}" if rua else ""

    # Criar documento do Word em branco (não usar template para evitar duplicação)
    contrato_doc = Document()

    # Preencher placeholders do modelo, se existirem
    placeholder_mapping = {
        "{{NOME}}": nome,
        "{{CPF}}": cpf,
        "{{RG}}": rg,
        "{{RUA}}": endereco_completo,
        "{{CONTRATANTE}}": nome_contratante,
        "{{CNPJ}}": cnpj_contratante,
    }

    # Sempre criar o contrato manualmente para evitar duplicação
    placeholders_found = False

    # Criar o contrato manualmente
    p_title = contrato_doc.add_paragraph()
    run_title = p_title.add_run("CONTRATO DE PRESTAÇÃO DE SERVIÇOS EM CAMPANHA ELEITORAL")
    run_title.bold = True
    run_title.font.size = Pt(14)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    contrato_texto = f"""
CONTRATANTE: ELEIÇÃO 2025 {nome_contratante}, PSB – Coligação: Para Reconstruir Iracema, composição PSB/PSD/UNIÃO, PREFEITO, inscrito no CNPJ sob o n° {cnpj_contratante}, com endereço na Rua João Tavares Magalhães, Nº 333, Alto da Paz, Iracema/CE, daqui por diante denominado CONTRATANTE;

CONTRATADO: {nome}, brasileiro(a), inscrito no CPF sob o n° {cpf}, portador(a) da Carteira de Identidade SSPCE {rg}, residente e domiciliado(a) {endereco_completo}, daqui por diante denominado CONTRATADO.

As partes acima qualificadas celebram entre si o presente CONTRATO DE PRESTAÇAO SERVIÇOS DURANTE PERIODO ELEITORAL, que se regerá pelas cláusulas abaixo estipuladas:

Cláusula 1ª - Os serviços objeto deste Contrato são de coordenação de equipes para divulgação de ações políticas, distribuição de material de propaganda, organização de reuniões, participação em eventos, reuniões e ações de cunho político da campanha do CONTRATANTE, tais como, mas não somente, caminhadas, comícios, etc, a serem prestados durante o período da campanha eleitoral de 2024.

Cláusula 2ª - Todo o material de propaganda política necessária para a execução dos serviços determinados na cláusula primeira será fornecido pelo CONTRATANTE.

Cláusula 3° - Pelos serviços aqui contratados, o CONTRATANTE pagará ao CONTRATADO a importância de R$ 400,00 (Quatrocentos reais), em parcela única, até o dia 06/10/2024, podendo ser antecipado.

Cláusula 4° - O presente contrato inicia-se no dia 01/09/2024 com vencimento em 06/10/2024, tendo caráter improrrogável, haja vista que é celebrado única e exclusivamente para o período eleitoral e regido pela Lei 9.504/97, não gerando, portanto, nenhum vínculo trabalhista entre as partes (art. 100 do citado diploma legal).

Cláusula 5ª- Os locais onde o CONTRATADO prestará os serviços serão indicados pelo CONTRATANTE, sendo que caso haja necessidade de deslocamento do CONTRATADO, este será responsável por seu transporte, alimentação e, se necessário, estadia, não lhe sendo devido nenhum valor extra em razão de deslocamento ou estadia.

Cláusula 6ª - O presente contrato não poderá ser rescindido por qualquer das partes antes do prazo avençado, sem prévio aviso de 48 horas, sendo garantido ao CONTRATADO o recebimento dos serviços efetivamente prestados.

Cláusula 7ª - O CONTRATADO declara para os devidos fins em Direito admitidos que cumprirá a Legislação Eleitoral, bem como reconhece que o presente Contrato não lhe dá direitos de preposto ou mesmo de agir em nome do CONTRATANTE.

Cláusula 8ª - Fica eleito o Foro da Comarca de Iracema/CE para dirimir eventuais dúvidas ou litígios decorrentes do presente contrato.

Iracema/CE, 01 de setembro de 2025.
"""

    for paragraph in contrato_texto.split("\n"):
        if paragraph.strip():
            p = contrato_doc.add_paragraph(paragraph.strip())
            p.style.font.size = Pt(12)

    # Assinaturas centralizadas
    p = contrato_doc.add_paragraph("\n______________________________________")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = contrato_doc.add_paragraph(nome_contratante)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = contrato_doc.add_paragraph(f"CNPJ {cnpj_contratante}")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = contrato_doc.add_paragraph("CONTRATANTE")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    contrato_doc.add_paragraph("\n")  # espaço entre assinaturas

    p = contrato_doc.add_paragraph("______________________________________")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = contrato_doc.add_paragraph(nome)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = contrato_doc.add_paragraph(f"CPF: {cpf}")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = contrato_doc.add_paragraph("CONTRATADO")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Adicionar recibo em nova página
    contrato_doc.add_page_break()
    adicionar_recibo(contrato_doc, receipt_num, nome_contratante, cnpj_contratante, nome, cpf, endereco_completo)

    # Arquivos temporários
    # Use the name from the spreadsheet (sanitized). If missing, fallback to SEM_NOME.
    raw_name = nome if nome and str(nome).strip() else "SEM_NOME"
    raw_name = str(raw_name).strip()
    # sanitize filename: remove characters invalid on Windows and collapse spaces
    nome_limpo = re.sub(r"[\\/:*?\"<>|]", "", raw_name)
    nome_limpo = re.sub(r"\s+", "_", nome_limpo)

    contrato_docx = os.path.join(output_dir, f"contrato_{nome_limpo}.docx")
    contrato_pdf = os.path.join(output_dir, f"contrato_{nome_limpo}.pdf")

    # If a file with the same name already exists, append the receipt number to avoid overwrite
    if os.path.exists(contrato_pdf) or os.path.exists(contrato_docx):
        contrato_docx = os.path.join(output_dir, f"contrato_{nome_limpo}_{receipt_num:03d}.docx")
        contrato_pdf = os.path.join(output_dir, f"contrato_{nome_limpo}_{receipt_num:03d}.pdf")

    # Salvar DOCX e converter para PDF
    contrato_doc.save(contrato_docx)
    try:
        # docx2pdf prints its own tqdm per-file; redirecionamos stdout/stderr
        # durante a chamada para evitar barras separadas e manter apenas a barra global.
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
            convert(contrato_docx, contrato_pdf)

        # remover DOCX somente se o PDF foi criado
        if os.path.exists(contrato_pdf):
            try:
                os.remove(contrato_docx)  # apaga o DOCX, só fica o PDF
            except Exception:
                pass
    except Exception as e:
        # Capturar possível saída silenciada para ajudar no debug
        err_out = buf.getvalue() if 'buf' in locals() else ''
        print(f"❌ Erro ao converter para PDF: {e}\n{err_out}")


# Ler a planilha e gerar contratos
try:
    df = pd.read_excel(nova_planilha)
    if df.empty:
        print("⚠️ Planilha vazia.")
    else:
        # Normalizar cabeçalhos
        df.columns = [col.strip().upper() for col in df.columns]

        # Função utilitária para encontrar coluna por fragmentos comuns
        def _find_column(df_columns, keywords):
            for kw in keywords:
                for col in df_columns:
                    if kw in col:
                        return col
            return None

        # Mapear colunas mais robustamente (aceita variações no cabeçalho)
        NOME_COL = _find_column(df.columns, ["NOM", "NOME", "NOME COMPLETO"] ) or "NOME"
        CPF_COL = _find_column(df.columns, ["CPF"]) or "CPF"
        RG_COL = _find_column(df.columns, ["RG", "IDENT", "IDENTIDADE"]) or "RG"
        RUA_COL = _find_column(df.columns, ["RUA", "END", "ENDERECO", "LOGRADOURO", "ADDRESS"]) or "RUA"

        # Atualizar a função para usar as colunas detectadas (fechamento sobre variáveis)
        def gerar_contrato_novo_row(row, receipt_num):
            # Extrair valores usando os nomes de coluna mapeados
            nome = str(row.get(NOME_COL, "")).strip() if not pd.isna(row.get(NOME_COL, None)) else ""
            cpf = str(row.get(CPF_COL, "")).strip() if not pd.isna(row.get(CPF_COL, None)) else ""
            rg = str(row.get(RG_COL, "")).strip() if not pd.isna(row.get(RG_COL, None)) else ""
            rua = str(row.get(RUA_COL, "")).strip() if not pd.isna(row.get(RUA_COL, None)) else ""

            # Reusar a função existente passando um mini-dicionário com as chaves esperadas
            local_row = {"NOME": nome, "CPF": cpf, "RG": rg, "RUA": rua}
            gerar_contrato_novo(local_row, receipt_num)

        # Usar uma barra de progresso única para todo o lote (0 -> 100%)
        total_rows = len(df)
        print(f"\n{'='*60}")
        print(f"🚀 INICIANDO GERAÇÃO DE {total_rows} CONTRATOS")
        print(f"{'='*60}\n")
        
        with tqdm(total=total_rows, unit=' PDFs', desc='📄 Gerando contratos', 
                  bar_format='{l_bar}{bar}| {n_fmt}/{total_fmt} [{elapsed}<{remaining}]',
                  colour='green', ncols=100) as pbar:
            for idx, row in df.iterrows():
                gerar_contrato_novo_row(row, idx + 1)
                pbar.update(1)
        
        print(f"\n{'='*60}")
        print(f"✅ CONCLUÍDO! {total_rows} contratos gerados com sucesso!")
        print(f"📁 Localização: {output_dir}")
        print(f"{'='*60}\n")
except Exception as e:
    print(f"❌ Erro ao processar a planilha: {e}")
