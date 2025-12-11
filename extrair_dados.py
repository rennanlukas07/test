import os
import re
import PyPDF2
from openpyxl import Workbook

# -------------------------------------------------------
# Função: extrai texto completo de um PDF
# -------------------------------------------------------
def extrair_texto_pdf(caminho_pdf):
    try:
        with open(caminho_pdf, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            partes = []
            for page in reader.pages:
                txt = page.extract_text()
                if txt:
                    partes.append(txt)
            return "\n".join(partes)
    except Exception as e:
        print("[ERRO leitura PDF]", caminho_pdf, e)
        return ""

# -------------------------------------------------------
# Função: separa o texto em blocos através de "CONTRATO"
# -------------------------------------------------------
def separar_blocos_por_contrato(texto):
    linhas = texto.splitlines()
    blocos = []
    atual = []

    for l in linhas:
        if l.strip().upper().startswith("CONTRATO"):
            if atual:
                blocos.append(atual)
            atual = [l]
        else:
            atual.append(l)
    if atual:
        blocos.append(atual)
    return blocos

# -------------------------------------------------------
# Extrair campos de um bloco
# -------------------------------------------------------
def extrair_campos_do_bloco(bloco):

    linhas = [l.strip() for l in bloco if l is not None]

    # --- código ---
    codigo = ""
    regex_codigo = re.compile(r"\bAB\s*\d{3}\s*\d{3}\s*\d{3}\s*BR\b", re.IGNORECASE)
    for l in linhas:
        m = regex_codigo.search(l)
        if m:
            codigo = m.group(0).replace(" ", "").upper()
            break

    # --- NF ---
    nf = ""
    regex_nf = re.compile(r"NF[:\s]*([0-9]+)", re.IGNORECASE)
    for l in linhas:
        m = regex_nf.search(l)
        if m:
            nf = m.group(1)
            break

    # --- nome ---
    nome = ""
    idx_ass = None
    for i, l in enumerate(linhas):
        up = l.upper()
        if "ASSINATURA" in up and "DOCUMENTO" in up:
            idx_ass = i
            break

    if idx_ass is not None and idx_ass + 1 < len(linhas):
        nome = linhas[idx_ass + 1].strip()

    # --- endereço ---
    endereco_bloc = []
    cep = ""
    municipio = ""
    uf = ""

    if nome:
        start = idx_ass + 2
        for j in range(start, len(linhas)):
            ln = linhas[j].strip()
            if not ln:
                continue

            endereco_bloc.append(ln)

            mcep = re.search(r"\b(\d{8})\b", ln)
            if mcep:
                cep = mcep.group(1)

                resto = re.sub(r"\b\d{8}\b", "", ln).strip()
                mmun = re.search(r"([A-Za-zÀ-ÿ\s\-\.]+)\/([A-Z]{2})", resto)

                if mmun:
                    municipio = mmun.group(1).strip()
                    uf = mmun.group(2).strip()
                else:
                    if j + 1 < len(linhas):
                        nxt = linhas[j + 1].strip()
                        mmun2 = re.search(r"([A-Za-zÀ-ÿ\s\-\.]+)\/([A-Z]{2})", nxt)
                        if mmun2:
                            municipio = mmun2.group(1).strip()
                            uf = mmun2.group(2).strip()

                break

    # --- mapeamento fixo ---
    logradouro = endereco_bloc[0] if len(endereco_bloc) >= 1 else ""
    complemento = endereco_bloc[1] if len(endereco_bloc) >= 2 else ""
    bairro = endereco_bloc[2] if len(endereco_bloc) >= 3 else ""

    # ------------------------------------------------------------
    # ⭐ REGRA FUNCIONAL (igual ao código antigo 100% funcional)
    #
    # SE "bairro" COMEÇA COM NÚMERO → bairro = complemento
    # complemento = ""
    # ------------------------------------------------------------
    if bairro and bairro[0].isdigit():
        bairro = complemento
        complemento = ""

    # resultado
    return {
        "codigo": codigo,
        "nome": nome,
        "logradouro": logradouro,
        "complemento": complemento,
        "bairro": bairro,
        "cep": cep,
        "municipio": municipio,
        "uf": uf,
        "nf": nf
    }


# -------------------------------------------------------
# PROCESSAR **LISTA DE PDFs**  (usado pelo app.py novo!)
# -------------------------------------------------------
def processar_arquivos(lista_pdfs):
    registros = []

    for caminho_pdf in lista_pdfs:
        texto = extrair_texto_pdf(caminho_pdf)
        if not texto:
            continue

        blocos = separar_blocos_por_contrato(texto)
        for bloco in blocos:
            r = extrair_campos_do_bloco(bloco)
            # só aceita blocos válidos
            if r.get("codigo") and r.get("nome"):
                registros.append(r)

    return registros


# -------------------------------------------------------
# PROCESSAR PASTA (compatibilidade antiga)
# -------------------------------------------------------
def processar_pasta(pasta_entrada):
    pdfs = []
    for arq in sorted(os.listdir(pasta_entrada)):
        if arq.lower().endswith(".pdf"):
            pdfs.append(os.path.join(pasta_entrada, arq))
    return processar_arquivos(pdfs)


# -------------------------------------------------------
# Exportar Excel (único formato agora)
# -------------------------------------------------------
def exportar_xlsx(registros, caminho_xlsx, campos):

    wb = Workbook()
    ws = wb.active
    ws.title = "Rastreios"

    ws.append([c.upper() for c in campos])

    for r in registros:
        ws.append([r.get(c, "") for c in campos])

    # auto ajuste das colunas
    for col in ws.columns:
        max_len = 0
        for cell in col:
            length = len(str(cell.value)) if cell.value else 0
            max_len = max(max_len, length)
        ws.column_dimensions[col[0].column_letter].width = max_len + 2

    wb.save(caminho_xlsx)
