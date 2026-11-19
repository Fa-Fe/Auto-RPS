import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import re
import sys
import shutil
import subprocess
import tempfile
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
import openpyxl

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet

MESES = [
    ("JAN", "Janeiro"),
    ("FEV", "Fevereiro"),
    ("MAR", "Março"),
    ("ABR", "Abril"),
    ("MAI", "Maio"),
    ("JUN", "Junho"),
    ("JUL", "Julho"),
    ("AGO", "Agosto"),
    ("SET", "Setembro"),
    ("OUT", "Outubro"),
    ("NOV", "Novembro"),
    ("DEZ", "Dezembro"),
]

# Padrão: Nome - MES - ANO_outroNomeC
PADRAO_NOME = re.compile(
    r"^(.+?)\s*-\s*(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)\s*-\s*(\d{4})_(.+)$"
)

CANDIDATOS_PASTA_PDF = ["1 P.D.F", "1 P. D.F", "1 P. D. F"]
NOME_PADRAO_PASTA_PDF = "1 P. D. F"

def normalizar_texto(texto):
    """Remove acentos e converte para maiúsculas para comparação segura de pastas."""
    sem_acento = "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )
    return sem_acento.upper().strip()

def substituir_mes_e_ano(texto, mes_antigo, mes_novo, ano_antigo, ano_novo):
    """Substitui o mês (mantendo caixa) e o ano (se tiver mudado)."""
    def repl(match):
        encontrado = match.group(0)
        if encontrado.isupper():
            return mes_novo.upper()
        elif encontrado[0].isupper():
            return mes_novo.capitalize()
        else:
            return mes_novo.lower()

    resultado = re.sub(re.escape(mes_antigo), repl, texto, flags=re.IGNORECASE)

    if ano_novo != ano_antigo:
        resultado = re.sub(rf"\b{ano_antigo}\b", str(ano_novo), resultado)

    return resultado

# --- NAVEGAÇÃO E CRIAÇÃO DE PASTAS ---

def encontrar_ou_criar_subpasta(pasta_pai, candidatos, nome_padrao):
    """
    Procura em pasta_pai a primeira subpasta que coincida com algum item de `candidatos`
    (ignorando maiúsculas, minúsculas e acentos). Se não achar, cria `nome_padrao`.
    """
    subpastas = [p for p in pasta_pai.iterdir() if p.is_dir()]
    for candidato in candidatos:
        cand_norm = normalizar_texto(candidato)
        for p in subpastas:
            if normalizar_texto(p.name) == cand_norm:
                return p

    nova_pasta = pasta_pai / nome_padrao
    nova_pasta.mkdir(parents=True, exist_ok=True)
    return nova_pasta

def localizar_exercicio_atual(caminho_arquivo, ano_original):
    """
    Sobe a partir do arquivo selecionado até achar 'EXERCÍCIO <ANO>'.
    Retorna (pasta_exercicio_atual, pasta_base_dos_exercicios).
    """
    ano_str = str(ano_original)
    for pai in caminho_arquivo.parents:
        nome_norm = normalizar_texto(pai.name)
        if "EXERCICIO" in nome_norm and ano_str in nome_norm:
            return pai, pai.parent

    # Fallback caso o arquivo não esteja dentro de uma pasta EXERCÍCIO <ANO>
    if len(caminho_arquivo.parents) >= 4:
        pasta_ex = caminho_arquivo.parents[2]
        return pasta_ex, pasta_ex.parent

    pasta_ex = caminho_arquivo.parent / f"EXERCÍCIO {ano_original}"
    pasta_ex.mkdir(parents=True, exist_ok=True)
    return pasta_ex, caminho_arquivo.parent

def obter_pasta_exercicio(base_exercicios, ano):
    """Procura 'EXERCÍCIO <ANO>' (ignorando acento/caixa). Se não existir, cria em MAIÚSCULAS."""
    ano_str = str(ano)
    for p in base_exercicios.iterdir():
        if p.is_dir():
            nome_norm = normalizar_texto(p.name)
            if "EXERCICIO" in nome_norm and ano_str in nome_norm:
                return p

    nova_pasta = base_exercicios / f"EXERCÍCIO {ano}"
    nova_pasta.mkdir(parents=True, exist_ok=True)
    return nova_pasta

def encontrar_pasta_mes(pasta_pdfs_raiz, indice_mes):
    """Procura ou cria a pasta do mês (ex: '1 JANEIRO', '3 MARCO') dentro da pasta de PDFs."""
    numero = indice_mes + 1
    nome_mes_norm = normalizar_texto(MESES[indice_mes][1])

    for item in pasta_pdfs_raiz.iterdir():
        if item.is_dir() and nome_mes_norm in normalizar_texto(item.name):
            return item

    nova_pasta = pasta_pdfs_raiz / f"{numero} {nome_mes_norm}"
    nova_pasta.mkdir(parents=True, exist_ok=True)
    return nova_pasta

def garantir_todas_pastas_meses(pasta_pdfs_raiz):
    """Garante que todas as 12 pastas de meses (1 JANEIRO a 12 DEZEMBRO) existam."""
    for idx in range(12):
        encontrar_pasta_mes(pasta_pdfs_raiz, idx)

def obter_pasta_pdfs(pasta_exercicio):
    """Procura '1 P.D.F', '1 P. D.F' ou '1 P. D. F'. Se não achar, cria '1 P. D. F' e os 12 meses."""
    pasta_pdfs = encontrar_ou_criar_subpasta(
        pasta_exercicio, CANDIDATOS_PASTA_PDF, NOME_PADRAO_PASTA_PDF
    )
    garantir_todas_pastas_meses(pasta_pdfs)
    return pasta_pdfs

def obter_pasta_planilha_novo_ano(pasta_exercicio, nome_pasta, outro_nome_pasta):
    """Procura ou cria a estrutura Nome/outroNomeC dentro do EXERCÍCIO do novo ano."""
    pasta_nome = encontrar_ou_criar_subpasta(pasta_exercicio, [nome_pasta], nome_pasta)
    return encontrar_ou_criar_subpasta(pasta_nome, [outro_nome_pasta], outro_nome_pasta)

# --- DUPLICAÇÃO DAS PLANILHAS ---

def duplicar_ods(caminho_base, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo):
    with zipfile.ZipFile(caminho_base, "r") as zin:
        with zipfile.ZipFile(caminho_destino, "w") as zout:
            for item in zin.infolist():
                conteudo = zin.read(item.filename)
                if item.filename in ("content.xml", "styles.xml"):
                    texto = substituir_mes_e_ano(
                        conteudo.decode("utf-8"), mes_antigo, mes_novo, ano_antigo, ano_novo
                    )
                    conteudo = texto.encode("utf-8")
                zout.writestr(item, conteudo, compress_type=item.compress_type)

def duplicar_xlsx(caminho_base, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo):
    wb = openpyxl.load_workbook(caminho_base)
    for sheet in wb.worksheets:
        sheet.title = substituir_mes_e_ano(sheet.title, mes_antigo, mes_novo, ano_antigo, ano_novo)
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = substituir_mes_e_ano(
                        cell.value, mes_antigo, mes_novo, ano_antigo, ano_novo
                    )
    wb.save(caminho_destino)

# --- GERAÇÃO DE PDF (CASCATA: LIBREOFFICE -> EXCEL -> REPORTLAB) ---

def encontrar_libreoffice():
    for cmd in ("soffice", "libreoffice"):
        caminho = shutil.which(cmd)
        if caminho:
            return caminho
    if sys.platform == "win32":
        for p in (
            Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        ):
            if p.exists():
                return str(p)
    return None

def gerar_pdfs_libreoffice(soffice_path, lista_arquivos, pasta_saida):
    cmd = [
        soffice_path,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", str(pasta_saida),
        *[str(arq) for arq in lista_arquivos],
    ]
    kwargs = {"stdout": subprocess.PIPE, "stderr": subprocess.PIPE, "check": True}
    if sys.platform == "win32":
        kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
    subprocess.run(cmd, **kwargs)

def gerar_pdfs_excel(lista_arquivos, pasta_saida):
    if sys.platform != "win32":
        return False
    try:
        import win32com.client
    except ImportError:
        return False

    excel = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        for arq in lista_arquivos:
            wb = excel.Workbooks.Open(str(arq.resolve()))
            caminho_pdf = pasta_saida / f"{arq.stem}.pdf"
            wb.ExportAsFixedFormat(0, str(caminho_pdf.resolve()))
            wb.Close(False)
        return True
    except Exception:
        return False
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass

def extrair_dados_para_pdf(caminho):
    ext = caminho.suffix.lower()
    abas = []
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(caminho, data_only=True)
        for sheet in wb.worksheets:
            linhas = [
                ["" if v is None else str(v) for v in row]
                for row in sheet.iter_rows(values_only=True)
                if any(v is not None for v in row)
            ]
            abas.append((sheet.title, linhas))
    elif ext == ".ods":
        ns = {
            "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
            "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
        }
        with zipfile.ZipFile(caminho, "r") as z:
            root_xml = ET.fromstring(z.read("content.xml"))
        for tabela in root_xml.findall(".//table:table", ns):
            nome_aba = tabela.attrib.get(f"{{{ns['table']}}}name", "Planilha")
            linhas = []
            for linha in tabela.findall("table:table-row", ns):
                rep_linha = int(linha.attrib.get(f"{{{ns['table']}}}number-rows-repeated", 1))
                valores = []
                for celula in linha:
                    if not (celula.tag.endswith("table-cell") or celula.tag.endswith("covered-table-cell")):
                        continue
                    rep_col = int(celula.attrib.get(f"{{{ns['table']}}}number-columns-repeated", 1))
                    paragrafos = ["".join(p.itertext()) for p in celula.findall("text:p", ns)]
                    texto = "\n".join(paragrafos) if paragrafos else ""
                    if not texto and rep_col > 50:
                        continue
                    valores.extend([texto] * rep_col)
                while valores and valores[-1] == "":
                    valores.pop()
                if not valores and rep_linha > 50:
                    continue
                if valores:
                    for _ in range(min(rep_linha, 50)):
                        linhas.append(valores)
            abas.append((nome_aba, linhas))
    return abas

def gerar_pdfs_reportlab(lista_arquivos, pasta_saida):
    styles = getSampleStyleSheet()
    estilo_celula = styles["Normal"]
    estilo_celula.fontSize = 8
    estilo_celula.leading = 10

    for arq in lista_arquivos:
        caminho_pdf = pasta_saida / f"{arq.stem}.pdf"
        doc = SimpleDocTemplate(
            str(caminho_pdf),
            pagesize=landscape(A4),
            leftMargin=20, rightMargin=20, topMargin=20, bottomMargin=20
        )
        elementos = []
        for idx, (nome_aba, linhas) in enumerate(extrair_dados_para_pdf(arq)):
            if idx > 0:
                elementos.append(PageBreak())
            elementos.append(Paragraph(f"<b>{nome_aba}</b>", styles["Heading3"]))
            elementos.append(Spacer(1, 8))
            if not linhas:
                continue
            max_cols = max(len(l) for l in linhas)
            dados_tabela = [
                [Paragraph(c.replace("\n", "<br/>"), estilo_celula) for c in (linha + [""] * (max_cols - len(linha)))]
                for linha in linhas
            ]
            tabela = Table(dados_tabela, repeatRows=1)
            tabela.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))
            elementos.append(tabela)
        if elementos:
            doc.build(elementos)

# --- FLUXO PRINCIPAL ---

def gerar_copias_anuais():
    root = tk.Tk()
    root.withdraw()

    # AVISO #
    prosseguir = messagebox.askokcancel(
        title = "AVISO",
        message =
        "• Antes de continuar, feche o LibreOffice/Excel para evitar erros na geração dos PDFs.\n"
        "• Selecione sempre um arquivo que seja de um mês completo. NÃO ESCOLHA UM MÊS COM VALORES FALTANDO.\n"
        "• Revise sempre os arquivos gerados, o responsável final ainda é você.\n"
        "Deseja prosseguir?",
        icon = "warning",    
    )
    if not prosseguir:
        return
    
    # 1. Seleciona apenas a planilha base
    caminho_str = filedialog.askopenfilename(
        title="Selecione a planilha base (.ods ou .xlsx)",
        filetypes=[
            ("Planilhas (ODS e Excel)", "*.ods *.xlsx"),
            ("Planilhas ODS", "*.ods"),
            ("Planilhas Excel", "*.xlsx"),
        ]
    )
    if not caminho_str:
        return

    caminho_original = Path(caminho_str)
    extensao = caminho_original.suffix.lower()
    nome_sem_ext = caminho_original.stem
    diretorio_original = caminho_original.parent

    # 2. Extrai Nome, MES, ANO e outroNomeC do nome do arquivo
    match = PADRAO_NOME.match(nome_sem_ext)
    if not match:
        messagebox.showerror(
            "Formato de nome inválido",
            f"O nome do arquivo não segue o padrão esperado:\n"
            f"'Nome - MES - ANO_outroNomeC'\n\n"
            f"Arquivo selecionado:\n{caminho_original.name}"
        )
        return

    nome_var, sigla_original, ano_str, outro_nome_var = match.groups()
    nome_var = nome_var.strip()
    outro_nome_var = outro_nome_var.strip()
    ano_original = int(ano_str)
    indice_inicial = next(i for i, (sigla, _) in enumerate(MESES) if sigla == sigla_original)
    mes_original = MESES[indice_inicial][1]

    # 3. Localiza automaticamente EXERCÍCIO <ANO> e a pasta de PDFs (criando se necessário)
    pasta_ex_atual, base_exercicios = localizar_exercicio_atual(caminho_original, ano_original)
    pasta_pdfs_atual = obter_pasta_pdfs(pasta_ex_atual)

    pastas_pdfs_por_ano = {ano_original: pasta_pdfs_atual}
    pastas_planilhas_por_ano = {ano_original: diretorio_original}

    itens_para_pdf = [(caminho_original, indice_inicial, ano_original)]
    arquivos_criados = 0

    # 4. Gera as 11 cópias seguintes (completando 1 ano / 12 meses)
    for offset in range(1, 12):
        novo_idx_mes = (indice_inicial + offset) % 12
        novo_ano = ano_original + ((indice_inicial + offset) // 12)
        nova_sigla, novo_mes = MESES[novo_idx_mes]

        # Se mudou de ano, localiza ou cria EXERCÍCIO <novo_ano> e suas subpastas
        if novo_ano not in pastas_planilhas_por_ano:
            pasta_ex_novo = obter_pasta_exercicio(base_exercicios, novo_ano)
            pastas_planilhas_por_ano[novo_ano] = obter_pasta_planilha_novo_ano(
                pasta_ex_novo, nome_var, outro_nome_var
            )
            pastas_pdfs_por_ano[novo_ano] = obter_pasta_pdfs(pasta_ex_novo)

        pasta_destino_planilha = pastas_planilhas_por_ano[novo_ano]
        novo_nome = f"{nome_var} - {nova_sigla} - {novo_ano}_{outro_nome_var}{extensao}"
        novo_caminho = pasta_destino_planilha / novo_nome

        try:
            if extensao == ".ods":
                duplicar_ods(caminho_original, novo_caminho, mes_original, novo_mes, ano_original, novo_ano)
            elif extensao == ".xlsx":
                duplicar_xlsx(caminho_original, novo_caminho, mes_original, novo_mes, ano_original, novo_ano)
            else:
                messagebox.showerror("Formato não suportado", f"Formato '{extensao}' não suportado.")
                return

            itens_para_pdf.append((novo_caminho, novo_idx_mes, novo_ano))
            arquivos_criados += 1
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao criar o arquivo {novo_nome}:\n{e}")
            return

    # 5. Gera todos os PDFs em pasta temporária e distribui nas pastas de cada mês/ano
    lista_planilhas = [arq for arq, _, _ in itens_para_pdf]
    metodo_usado = None

    with tempfile.TemporaryDirectory() as pasta_temp_str:
        pasta_temp = Path(pasta_temp_str)

        soffice = encontrar_libreoffice()
        if soffice:
            try:
                gerar_pdfs_libreoffice(soffice, lista_planilhas, pasta_temp)
                metodo_usado = "LibreOffice (formatação original mantida)"
            except Exception:
                metodo_usado = None

        if metodo_usado is None:
            if gerar_pdfs_excel(lista_planilhas, pasta_temp):
                metodo_usado = "Microsoft Excel (formatação original mantida)"

        if metodo_usado is None:
            try:
                gerar_pdfs_reportlab(lista_planilhas, pasta_temp)
                metodo_usado = "Modo simplificado (sem Office/LibreOffice instalado)"
            except Exception as e:
                messagebox.showerror(
                    "Erro ao gerar PDFs",
                    f"As planilhas foram criadas, mas não foi possível gerar os PDFs:\n{e}"
                )
                return

        pdfs_movidos = 0
        for arq_planilha, idx_mes, ano_item in itens_para_pdf:
            pdf_gerado = pasta_temp / f"{arq_planilha.stem}.pdf"
            if pdf_gerado.exists():
                pasta_pdfs_ano = pastas_pdfs_por_ano[ano_item]
                pasta_destino_mes = encontrar_pasta_mes(pasta_pdfs_ano, idx_mes)
                shutil.move(str(pdf_gerado), str(pasta_destino_mes / pdf_gerado.name))
                pdfs_movidos += 1

    messagebox.showinfo(
        "Concluído",
        f"{arquivos_criados} planilha(s) ({extensao}) criada(s) para o ciclo de 1 ano!\n"
        f"{pdfs_movidos} PDF(s) distribuído(s) nas pastas dos respectivos meses e anos.\n\n"
        f"Conversão de PDF via: {metodo_usado}"
    )

if __name__ == "__main__":
    gerar_copias_anuais()