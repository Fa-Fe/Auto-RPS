from pathlib import Path
from datetime import date
import calendar
import colorsys
import copy
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
import zipfile

# --- TEXTOS DAS LINHAS (DEFINA MANUALMENTE AQUI NO CÓDIGO) ---
linha_original = "TOTAL MENSAL À FATURAR"
linha_de_baixo = "TOTAL MENSAL À FATURAR (período: entre {data_inicio_mes} e {data_fim_mes})"
linha_observacao = "OBS: Estão sendo faturados apenas {dias_cobrados} dias em decorrência do término do contrato."

MESES = (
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
)

# Padrão: Nome - MES - ANO_nome_pasta
PADRAO_NOME = re.compile(
    r"^(.+?)\s*-\s*(JAN|FEV|MAR|ABR|MAI|JUN|JUL|AGO|SET|OUT|NOV|DEZ)\s*-\s*(\d{4})_(.+)$"
)

CANDIDATOS_PASTA_PDF = ("1 P.D.F", "1 P. D.F", "1 P. D. F")
NOME_PADRAO_PASTA_PDF = "1 P. D. F"

# Expressões regulares pré-compiladas para evitar recompilação em loops
_RE_DIGITOS = re.compile(r"\D")
_RE_NAO_NUM_MOEDA = re.compile(r"[^\d,.\-]")
_RE_SO_MOEDA = re.compile(r"[R$\s\d.,\-]+")
_RE_SUFIXO_DIAS = re.compile(r"\s+\d+\s*dias?$", re.IGNORECASE)
_RE_XMLNS = re.compile(r'xmlns:([a-zA-Z0-9_\-]+)="([^"]+)"')
_RE_DOC_CONTENT = re.compile(r"<office:document-content\b[^>]*>")
_RE_COORD = re.compile(r"([A-Z]+)(\d+)")

# Namespaces OpenDocument (.ods)
_NS_TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
_NS_TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
_NS_OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
_NS_STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
_NS_FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
_NS_CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"

_ODS_NS_MAP = {
    "table": _NS_TABLE,
    "text": _NS_TEXT,
    "office": _NS_OFFICE,
}


def _importar_openpyxl():
    ## Carrega openpyxl apenas sob demanda (arquivos .xlsx), mantendo a inicialização leve para .ods. ##
    import openpyxl
    return openpyxl


# --- UTILITÁRIOS DE TEXTO, MOEDA E DATA ---

def normalizar_texto(texto):
    ## Remove acentos e converte para maiúsculas para comparação segura de pastas/rótulos. ##
    sem_acento = "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )
    return sem_acento.upper().strip()


def formatar_moeda_brl(valor, com_simbolo=True):
    ## Formata float no padrão brasileiro (ex: 'R$ 1.234,56' ou '1.234,56'). ##
    num_fmt = f"{float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {num_fmt}" if com_simbolo else num_fmt


_formatar_moeda_brl = formatar_moeda_brl


def _converter_texto_moeda(texto):
    ## Converte string monetária (ex: 'R$ 109.268,63' ou '109268.63') para float. ##
    if texto is None:
        return None
    if isinstance(texto, (int, float)):
        return float(texto)
    limpo = _RE_NAO_NUM_MOEDA.sub("", str(texto).strip())
    if not limpo:
        return None
    if "," in limpo and "." in limpo:
        if limpo.rfind(",") > limpo.rfind("."):
            limpo = limpo.replace(".", "").replace(",", ".")
        else:
            limpo = limpo.replace(",", "")
    elif "," in limpo:
        limpo = limpo.replace(",", ".")
    try:
        return float(limpo)
    except ValueError:
        return None


def substituir_mes_e_ano(texto, mes_antigo, mes_novo, ano_antigo, ano_novo):
    ## Substitui o mês (mantendo caixa) e o ano (se tiver mudado). ##
    if mes_antigo.lower() != mes_novo.lower():
        mes_upper = mes_novo.upper()
        mes_cap = mes_novo.capitalize()
        mes_lower = mes_novo.lower()

        def repl(match):
            encontrado = match.group(0)
            if encontrado.isupper():
                return mes_upper
            if encontrado[0].isupper():
                return mes_cap
            return mes_lower

        texto = re.sub(re.escape(mes_antigo), repl, texto, flags=re.IGNORECASE)

    if ano_novo != ano_antigo:
        texto = re.sub(rf"\b{ano_antigo}\b", str(ano_novo), texto)

    return texto


def extrair_info_nome_arquivo(caminho_original):
    ## Extrai Nome, sigla do mês, ano, índice do mês, nome do mês e nome_pasta do arquivo base. ##
    match = PADRAO_NOME.match(caminho_original.stem)
    if not match:
        return None

    nome_var, sigla_original, ano_str, outro_nome_var = match.groups()
    nome_var = nome_var.strip()
    outro_nome_var = _RE_SUFIXO_DIAS.sub("", outro_nome_var.strip())
    ano_original = int(ano_str)
    indice_inicial = next(i for i, (sigla, _) in enumerate(MESES) if sigla == sigla_original)

    return {
        "nome_var": nome_var,
        "sigla_original": sigla_original,
        "ano_original": ano_original,
        "indice_inicial": indice_inicial,
        "mes_original": MESES[indice_inicial][1],
        "outro_nome_var": outro_nome_var,
    }


def interpretar_data(texto):
    ## Converte string DD/MM/AAAA (ou D/M/AAAA, DD-MM-AAAA, DDMMAAAA) em datetime.date. ##
    limpo = texto.strip()
    apenas_digitos = _RE_DIGITOS.sub("", limpo)

    if len(apenas_digitos) == 8 and (limpo.isdigit() or not re.search(r"[/\-.]", limpo)):
        return date(int(apenas_digitos[4:8]), int(apenas_digitos[2:4]), int(apenas_digitos[0:2]))

    partes = re.split(r"[/\-.]", limpo)
    if len(partes) != 3:
        raise ValueError("Use o formato DD/MM/AAAA.")

    dia, mes, ano = int(partes[0]), int(partes[1]), int(partes[2])
    if ano < 100:
        ano += 2000
    if not (1900 <= ano <= 2200):
        raise ValueError("Ano fora do intervalo permitido (1900 a 2200).")
    return date(ano, mes, dia)


# --- NAVEGAÇÃO E CRIAÇÃO DE PASTAS ---

def encontrar_ou_criar_subpasta(pasta_pai, candidatos, nome_padrao):
    ## Procura a primeira subpasta que coincida com `candidatos` (sem acento/caixa); senão cria `nome_padrao`. ##
    subpastas = {normalizar_texto(p.name): p for p in pasta_pai.iterdir() if p.is_dir()}
    for candidato in candidatos:
        encontrada = subpastas.get(normalizar_texto(candidato))
        if encontrada:
            return encontrada

    nova_pasta = pasta_pai / nome_padrao
    nova_pasta.mkdir(parents=True, exist_ok=True)
    return nova_pasta


def localizar_exercicio_atual(caminho_arquivo, ano_original):
    ## Sobe a partir do arquivo selecionado até achar 'EXERCÍCIO <ANO>'. ##
    ano_str = str(ano_original)
    for pai in caminho_arquivo.parents:
        nome_norm = normalizar_texto(pai.name)
        if "EXERCICIO" in nome_norm and ano_str in nome_norm:
            return pai, pai.parent

    if len(caminho_arquivo.parents) >= 4:
        pasta_ex = caminho_arquivo.parents[2]
        return pasta_ex, pasta_ex.parent

    pasta_ex = caminho_arquivo.parent / f"EXERCÍCIO {ano_original}"
    pasta_ex.mkdir(parents=True, exist_ok=True)
    return pasta_ex, caminho_arquivo.parent


def obter_pasta_exercicio(base_exercicios, ano):
    ## Procura 'EXERCÍCIO <ANO>' (ignorando acento/caixa). Se não existir, cria em MAIÚSCULAS. ##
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
    ## Procura ou cria a pasta do mês (ex: '1 JANEIRO', '3 MARCO') dentro da pasta de PDFs. ##
    nome_mes_norm = normalizar_texto(MESES[indice_mes][1])
    for item in pasta_pdfs_raiz.iterdir():
        if item.is_dir() and nome_mes_norm in normalizar_texto(item.name):
            return item

    nova_pasta = pasta_pdfs_raiz / f"{indice_mes + 1} {nome_mes_norm}"
    nova_pasta.mkdir(parents=True, exist_ok=True)
    return nova_pasta


def obter_pasta_pdfs(pasta_exercicio):
    ## Procura/cria a pasta '1 P. D. F' e garante as 12 subpastas mensais, retornando (pasta_pdfs, mapa_meses). ##
    pasta_pdfs = encontrar_ou_criar_subpasta(
        pasta_exercicio, CANDIDATOS_PASTA_PDF, NOME_PADRAO_PASTA_PDF
    )
    subpastas_existentes = [(normalizar_texto(p.name), p) for p in pasta_pdfs.iterdir() if p.is_dir()]
    mapa_meses = {}
    for idx in range(12):
        nome_mes_norm = normalizar_texto(MESES[idx][1])
        achada = next((p for n, p in subpastas_existentes if nome_mes_norm in n), None)
        if achada is None:
            achada = pasta_pdfs / f"{idx + 1} {nome_mes_norm}"
            achada.mkdir(parents=True, exist_ok=True)
        mapa_meses[idx] = achada
    return pasta_pdfs, mapa_meses


def obter_pasta_planilha_novo_ano(pasta_exercicio, nome_pasta, outro_nome_pasta):
    ## Procura ou cria a estrutura Nome/nome_pasta dentro do EXERCÍCIO do novo ano. ##
    pasta_nome = encontrar_ou_criar_subpasta(pasta_exercicio, (nome_pasta,), nome_pasta)
    return encontrar_ou_criar_subpasta(pasta_nome, (outro_nome_pasta,), outro_nome_pasta)


# --- FORMATAÇÃO DE TEXTOS E CORES DAS LINHAS ---

def formatar_texto_linha_baixo(template, ano, mes, data_inicio, data_fim):
    ## Preenche na linha de baixo os dias reais do calendário para aquele mês (ex: 10/10 e 31/10). ##
    dia_ini_cal = data_inicio.day if (ano, mes) == (data_inicio.year, data_inicio.month) else 1
    dia_fim_cal = (
        data_fim.day
        if (ano, mes) == (data_fim.year, data_fim.month)
        else calendar.monthrange(ano, mes)[1]
    )

    data_ini_curta = f"{dia_ini_cal:02d}/{mes:02d}"
    data_fim_curta = f"{dia_fim_cal:02d}/{mes:02d}"
    data_ini_completa = f"{dia_ini_cal:02d}/{mes:02d}/{ano:04d}"
    data_fim_completa = f"{dia_fim_cal:02d}/{mes:02d}/{ano:04d}"

    texto = str(template)
    substituicoes = (
        ("{data_inicio_mes}", data_ini_curta),
        ("{data_fim_mes}", data_fim_curta),
        ("{datainicio}", data_ini_curta),
        ("{data_inicio}", data_ini_curta),
        ("{datafim}", data_fim_curta),
        ("{data_fim}", data_fim_curta),
        ("{fim do mes}", data_fim_curta),
        ("{fim_do_mes}", data_fim_curta),
        ("{data_inicio_completa}", data_ini_completa),
        ("{data_fim_completa}", data_fim_completa),
    )
    for chave, valor in substituicoes:
        if chave in texto.lower():
            texto = re.sub(re.escape(chave), valor, texto, flags=re.IGNORECASE)
    return texto


def formatar_texto_observacao(template, data_inicio, data_fim, dias_cobrados=None):
    ## Preenche na linha de observação (exibida apenas no último mês, se quebrado) os dias cobrados e datas. ##
    if not template:
        return None

    if dias_cobrados is None:
        dias_cobrados = calcular_cobranca_mes(data_fim.year, data_fim.month, data_inicio, data_fim, 1.0)["dias_cobrados"]
    dias_str = str(int(dias_cobrados))

    ini_str = data_inicio.strftime("%d/%m/%Y")
    fim_str = data_fim.strftime("%d/%m/%Y")
    ini_curta = data_inicio.strftime("%d/%m")
    fim_curta = data_fim.strftime("%d/%m")

    texto = str(template)
    substituicoes = (
        ("{dias_cobrados}", dias_str),
        ("{dias}", dias_str),
        ("{data_inicio}", ini_str),
        ("{datainicio}", ini_str),
        ("{data_inicio_contrato}", ini_str),
        ("{data_fim}", fim_str),
        ("{datafim}", fim_str),
        ("{data_fim_contrato}", fim_str),
        ("{data_inicio_curta}", ini_curta),
        ("{data_fim_curta}", fim_curta),
    )
    for chave, valor in substituicoes:
        if chave in texto.lower():
            texto = re.sub(re.escape(chave), valor, texto, flags=re.IGNORECASE)
    return texto


def _escurecer_cor_hex(cor_hex, reducao_luminosidade=0.12):
    ## Retorna 1 tom mais escuro na mesma escala cromática (reduzindo a luminosidade HLS). ##
    if not cor_hex:
        return cor_hex
    texto = str(cor_hex).strip()
    tem_hash = texto.startswith("#")
    limpo = texto.lstrip("#")

    prefixo_alpha = ""
    if len(limpo) == 8:
        prefixo_alpha, limpo = limpo[:2], limpo[2:]
    elif len(limpo) != 6:
        return cor_hex

    try:
        r = int(limpo[0:2], 16) / 255.0
        g = int(limpo[2:4], 16) / 255.0
        b = int(limpo[4:6], 16) / 255.0
    except ValueError:
        return cor_hex

    h, l, s = colorsys.rgb_to_hls(r, g, b)
    nr, ng, nb = colorsys.hls_to_rgb(h, max(0.0, l - reducao_luminosidade), s)
    hex_rgb = f"{int(round(nr * 255)):02x}{int(round(ng * 255)):02x}{int(round(nb * 255)):02x}"
    return f"#{hex_rgb}" if tem_hash else f"{prefixo_alpha}{hex_rgb}".upper()


# --- DUPLICAÇÃO E ALTERAÇÃO DE LINHAS NAS PLANILHAS (.ODS E .XLSX) ---

def _normalizar_lista_alteracoes(alteracao_celula):
    if not alteracao_celula:
        return []
    return [alteracao_celula] if isinstance(alteracao_celula, dict) else list(alteracao_celula)


def _aplicar_tom_mais_escuro_linha_ods(root, nova_linha_elem):
    ## Clona os estilos das células pintadas da linha duplicada com 1 tom mais escuro. ##
    auto_styles = root.find(f".//{{{_NS_OFFICE}}}automatic-styles")
    if auto_styles is None:
        return

    attr_style_name = f"{{{_NS_STYLE}}}name"
    attr_table_style = f"{{{_NS_TABLE}}}style-name"
    attr_bg_color = f"{{{_NS_FO}}}background-color"

    mapa_estilos = {
        st.attrib.get(attr_style_name): st
        for st in auto_styles.findall(f"{{{_NS_STYLE}}}style")
        if st.attrib.get(attr_style_name)
    }

    for celula in nova_linha_elem:
        if not (celula.tag.endswith("table-cell") or celula.tag.endswith("covered-table-cell")):
            continue
        nome_est = celula.attrib.get(attr_table_style)
        est_orig = mapa_estilos.get(nome_est)
        if est_orig is None:
            continue

        props = est_orig.find(f"{{{_NS_STYLE}}}table-cell-properties")
        if props is None:
            continue
        cor_bg = props.attrib.get(attr_bg_color)
        if not cor_bg or cor_bg.lower() == "transparent":
            continue

        novo_nome_est = f"{nome_est}_escuro"
        if novo_nome_est not in mapa_estilos:
            est_novo = copy.deepcopy(est_orig)
            est_novo.attrib[attr_style_name] = novo_nome_est
            props_novo = est_novo.find(f"{{{_NS_STYLE}}}table-cell-properties")
            if props_novo is not None:
                props_novo.attrib[attr_bg_color] = _escurecer_cor_hex(cor_bg)
            auto_styles.append(est_novo)
            mapa_estilos[novo_nome_est] = est_novo

        celula.attrib[attr_table_style] = novo_nome_est


def _definir_texto_celula_ods(celula, novo_texto):
    ## Atualiza apenas o texto (<text:p> / <text:span>) da célula .ods preservando o estilo. ##
    ps = celula.findall(f"{{{_NS_TEXT}}}p")
    if ps:
        p = ps[0]
        for p_extra in ps[1:]:
            celula.remove(p_extra)
        if len(p) == 1 and p[0].tag.endswith("span"):
            span = p[0]
            atrib_span = dict(span.attrib)
            span.clear()
            span.attrib.update(atrib_span)
            span.text = novo_texto
            p.text = None
        else:
            atrib_p = dict(p.attrib)
            p.clear()
            p.attrib.update(atrib_p)
            p.text = novo_texto
    else:
        ET.SubElement(celula, f"{{{_NS_TEXT}}}p").text = novo_texto


def _atualizar_rotulo_texto_linha_ods(linha_elem, coluna_alvo, novo_rotulo):
    ## Substitui na linha o texto descritivo (diferente da célula de valor `coluna_alvo`). ##
    attr_rep_col = f"{{{_NS_TABLE}}}number-columns-repeated"
    attr_type = f"{{{_NS_OFFICE}}}value-type"

    col_atual = 1
    encontrou_texto = False
    primeira_celula = None

    for celula in list(linha_elem):
        if not (celula.tag.endswith("table-cell") or celula.tag.endswith("covered-table-cell")):
            continue
        rep_col = int(celula.attrib.get(attr_rep_col, 1))
        if celula.tag.endswith("table-cell"):
            if primeira_celula is None and col_atual != coluna_alvo:
                primeira_celula = celula
            if not (col_atual <= coluna_alvo < col_atual + rep_col):
                txt = "".join(celula.itertext()).strip()
                if txt and (celula.attrib.get(attr_type) == "string" or not _RE_SO_MOEDA.fullmatch(txt)):
                    _definir_texto_celula_ods(celula, novo_rotulo)
                    encontrou_texto = True
        col_atual += rep_col

    if not encontrou_texto and primeira_celula is not None:
        _definir_texto_celula_ods(primeira_celula, novo_rotulo)


def _desmembrar_elemento_repetido_ods(pai, elem, idx_inicio, idx_alvo, rep, attr_rep):
    ## Separa um elemento XML com number-*-repeated > 1 em até 3 partes (antes, alvo, depois). ##
    if rep <= 1:
        return elem
    pos = list(pai).index(elem)
    antes = idx_alvo - idx_inicio
    depois = (idx_inicio + rep - 1) - idx_alvo
    pai.remove(elem)

    if antes > 0:
        c_antes = copy.deepcopy(elem)
        if antes == 1:
            c_antes.attrib.pop(attr_rep, None)
        else:
            c_antes.attrib[attr_rep] = str(antes)
        pai.insert(pos, c_antes)
        pos += 1

    c_alvo = copy.deepcopy(elem)
    c_alvo.attrib.pop(attr_rep, None)
    pai.insert(pos, c_alvo)
    pos += 1

    if depois > 0:
        c_depois = copy.deepcopy(elem)
        if depois == 1:
            c_depois.attrib.pop(attr_rep, None)
        else:
            c_depois.attrib[attr_rep] = str(depois)
        pai.insert(pos, c_depois)

    return c_alvo


def _obter_celula_coluna_ods(linha_elem, coluna_alvo):
    attr_rep_col = f"{{{_NS_TABLE}}}number-columns-repeated"
    col_atual = 1
    for celula in list(linha_elem):
        if not (celula.tag.endswith("table-cell") or celula.tag.endswith("covered-table-cell")):
            continue
        rep_col = int(celula.attrib.get(attr_rep_col, 1))
        if col_atual <= coluna_alvo < col_atual + rep_col:
            return _desmembrar_elemento_repetido_ods(
                linha_elem, celula, col_atual, coluna_alvo, rep_col, attr_rep_col
            )
        col_atual += rep_col
    return None


def _criar_linha_observacao_ods(root, linha_referencia_elem, texto_obs):
    ## Cria a linha de observação ("obs.: ...") abaixo da linha duplicada no .ods. ##
    attr_table_style = f"{{{_NS_TABLE}}}style-name"
    linha_obs = ET.Element(f"{{{_NS_TABLE}}}table-row")
    if attr_table_style in linha_referencia_elem.attrib:
        linha_obs.attrib[attr_table_style] = linha_referencia_elem.attrib[attr_table_style]

    cel_obs = ET.SubElement(linha_obs, f"{{{_NS_TABLE}}}table-cell")
    cel_obs.attrib[f"{{{_NS_OFFICE}}}value-type"] = "string"
    cel_obs.attrib[f"{{{_NS_CALCEXT}}}value-type"] = "string"

    auto_styles = root.find(f".//{{{_NS_OFFICE}}}automatic-styles")
    if auto_styles is not None:
        if any(st.attrib.get(f"{{{_NS_STYLE}}}name") == "ce22" for st in auto_styles.findall(f"{{{_NS_STYLE}}}style")):
            cel_obs.attrib[attr_table_style] = "ce22"

    ET.SubElement(cel_obs, f"{{{_NS_TEXT}}}p").text = texto_obs
    cel_vazia = ET.SubElement(linha_obs, f"{{{_NS_TABLE}}}table-cell")
    cel_vazia.attrib[f"{{{_NS_TABLE}}}number-columns-repeated"] = "1023"
    return linha_obs


def _alterar_celulas_xml_ods(texto_xml, alteracoes_celulas):
    ##
    # Duplica a linha da célula selecionada em cada aba, preservando o valor original na linha de cima,
    # aplicando texto + 1 tom mais escuro + valor calculado na linha de baixo e observação no último mês.
    ##
    lista_alt = _normalizar_lista_alteracoes(alteracoes_celulas)
    if not lista_alt:
        return texto_xml

    match_cabecalho = _RE_DOC_CONTENT.search(texto_xml)
    cabecalho_original = match_cabecalho.group(0) if match_cabecalho else None

    for prefixo, uri in _RE_XMLNS.findall(texto_xml):
        ET.register_namespace(prefixo, uri)

    root = ET.fromstring(texto_xml.encode("utf-8"))
    tabelas = root.findall(f".//{{{_NS_TABLE}}}table")
    attr_rep_lin = f"{{{_NS_TABLE}}}number-rows-repeated"
    attr_val = f"{{{_NS_OFFICE}}}value"
    attr_type = f"{{{_NS_OFFICE}}}value-type"

    for alt in lista_alt:
        idx_aba = alt.get("idx_aba", 0)
        if not (0 <= idx_aba < len(tabelas)):
            continue

        tabela = tabelas[idx_aba]
        linha_alvo = int(alt["linha"])
        coluna_alvo = int(alt.get("coluna", 1))
        novo_valor = round(float(alt["novo_valor"]), 2) if alt.get("novo_valor") is not None else None
        txt_lin_orig = alt.get("texto_linha_original", linha_original)
        txt_lin_baixo = alt.get("texto_linha_baixo", linha_de_baixo)
        txt_lin_obs = alt.get("texto_linha_observacao")

        lin_atual = 1
        for linha_elem in list(tabela):
            if not linha_elem.tag.endswith("table-row"):
                continue
            rep_lin = int(linha_elem.attrib.get(attr_rep_lin, 1))
            if lin_atual <= linha_alvo < lin_atual + rep_lin:
                linha_elem = _desmembrar_elemento_repetido_ods(
                    tabela, linha_elem, lin_atual, linha_alvo, rep_lin, attr_rep_lin
                )

                nova_linha_elem = copy.deepcopy(linha_elem)

                # 1) Linha original: atualiza apenas o texto, mantendo valor/fórmula intactos
                _atualizar_rotulo_texto_linha_ods(linha_elem, coluna_alvo, txt_lin_orig)

                # 2) Linha de baixo: texto de período, 1 tom mais escuro e valor calculado
                _atualizar_rotulo_texto_linha_ods(nova_linha_elem, coluna_alvo, txt_lin_baixo)
                _aplicar_tom_mais_escuro_linha_ods(root, nova_linha_elem)

                if novo_valor is not None:
                    cel_val = _obter_celula_coluna_ods(nova_linha_elem, coluna_alvo)
                    if cel_val is not None:
                        for k in list(cel_val.attrib.keys()):
                            if k.endswith("formula"):
                                del cel_val.attrib[k]

                        texto_antigo = "".join(cel_val.itertext()).strip()
                        tem_rs = ("R$" in texto_antigo) or ("R$" in str(alt.get("texto_original", "")))
                        novo_texto = formatar_moeda_brl(novo_valor, com_simbolo=tem_rs)

                        if attr_val in cel_val.attrib or cel_val.attrib.get(attr_type) in ("float", "currency"):
                            cel_val.attrib[attr_val] = f"{novo_valor:.2f}"
                        _definir_texto_celula_ods(cel_val, novo_texto)

                pos_linha = list(tabela).index(linha_elem)
                tabela.insert(pos_linha + 1, nova_linha_elem)
                linhas_inseridas = 1

                # 3) Observação exclusiva no último mês
                if txt_lin_obs:
                    tabela.insert(pos_linha + 2, _criar_linha_observacao_ods(root, linha_elem, txt_lin_obs))
                    linhas_inseridas = 2

                # Desconta do bloco de linhas vazias no final da aba para manter exatas 1.048.576 linhas
                for lin_fim in reversed(list(tabela)):
                    if lin_fim.tag.endswith("table-row"):
                        rep_ult = int(lin_fim.attrib.get(attr_rep_lin, 1))
                        if rep_ult > 100:
                            lin_fim.attrib[attr_rep_lin] = str(rep_ult - linhas_inseridas)
                            break
                break
            lin_atual += rep_lin

    xml_saida = ET.tostring(root, encoding="utf-8", xml_declaration=False).decode("utf-8")
    if cabecalho_original:
        xml_saida = _RE_DOC_CONTENT.sub(cabecalho_original, xml_saida, count=1)
    return '<?xml version="1.0" encoding="UTF-8"?>\n' + xml_saida


def _carregar_matriz_ods_em_memoria(caminho_base):
    ## Lê o arquivo .ods uma única vez para a memória, evitando reabrir e descompactar a cada mês. ##
    itens = []
    with zipfile.ZipFile(caminho_base, "r") as zin:
        for info in zin.infolist():
            dados = zin.read(info.filename)
            if info.filename in ("content.xml", "styles.xml"):
                itens.append((info, dados.decode("utf-8"), True))
            else:
                itens.append((info, dados, False))
    return itens


def _salvar_ods_de_matriz(itens_matriz, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracao_celula=None):
    lista_alt = _normalizar_lista_alteracoes(alteracao_celula)
    with zipfile.ZipFile(caminho_destino, "w") as zout:
        for info_orig, dados, eh_xml in itens_matriz:
            novo_info = zipfile.ZipInfo(info_orig.filename, date_time=info_orig.date_time)
            novo_info.compress_type = info_orig.compress_type
            if eh_xml:
                texto = substituir_mes_e_ano(dados, mes_antigo, mes_novo, ano_antigo, ano_novo)
                if info_orig.filename == "content.xml" and lista_alt:
                    texto = _alterar_celulas_xml_ods(texto, lista_alt)
                zout.writestr(novo_info, texto.encode("utf-8"))
            else:
                zout.writestr(novo_info, dados)


def duplicar_ods(caminho_base, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracao_celula=None):
    itens_matriz = _carregar_matriz_ods_em_memoria(caminho_base)
    _salvar_ods_de_matriz(
        itens_matriz, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracao_celula
    )


def duplicar_xlsx(caminho_base, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracao_celula=None):
    openpyxl = _importar_openpyxl()
    lista_alt = _normalizar_lista_alteracoes(alteracao_celula)
    wb = openpyxl.load_workbook(caminho_base)

    for sheet in wb.worksheets:
        sheet.title = substituir_mes_e_ano(sheet.title, mes_antigo, mes_novo, ano_antigo, ano_novo)
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = substituir_mes_e_ano(
                        cell.value, mes_antigo, mes_novo, ano_antigo, ano_novo
                    )

    for alt in lista_alt:
        idx_aba = alt.get("idx_aba", 0)
        if not (0 <= idx_aba < len(wb.worksheets)):
            continue

        sheet_alvo = wb.worksheets[idx_aba]
        lin = int(alt["linha"])
        col = int(alt.get("coluna", 1))
        novo_valor = round(float(alt["novo_valor"]), 2) if alt.get("novo_valor") is not None else None
        max_col = max(sheet_alvo.max_column, col)
        txt_lin_orig = alt.get("texto_linha_original", linha_original)
        txt_lin_baixo = alt.get("texto_linha_baixo", linha_de_baixo)
        txt_lin_obs = alt.get("texto_linha_observacao")
        qtd_novas_linhas = 2 if txt_lin_obs else 1

        # Preserva células mescladas na linha duplicada e desloca mesclagens abaixo dela
        novos_merges = []
        for rng in list(sheet_alvo.merged_cells.ranges):
            min_c, min_r, max_c, max_r = rng.bounds
            sheet_alvo.unmerge_cells(str(rng))
            if min_r > lin:
                novos_merges.append((min_r + qtd_novas_linhas, min_c, max_r + qtd_novas_linhas, max_c))
            elif min_r == lin and max_r == lin:
                novos_merges.append((min_r, min_c, max_r, max_c))
                novos_merges.append((lin + 1, min_c, lin + 1, max_c))
            elif min_r <= lin < max_r:
                novos_merges.append((min_r, min_c, max_r + qtd_novas_linhas, max_c))
            else:
                novos_merges.append((min_r, min_c, max_r, max_c))

        sheet_alvo.insert_rows(lin + 1, amount=qtd_novas_linhas)
        if sheet_alvo.row_dimensions[lin].height is not None:
            sheet_alvo.row_dimensions[lin + 1].height = sheet_alvo.row_dimensions[lin].height

        colunas_texto = []
        for c in range(1, max_col + 1):
            cel_orig = sheet_alvo.cell(row=lin, column=c)
            cel_baixo = sheet_alvo.cell(row=lin + 1, column=c)
            cel_baixo.value = cel_orig.value
            if cel_orig.has_style:
                cel_baixo.font = copy.copy(cel_orig.font)
                cel_baixo.fill = copy.copy(cel_orig.fill)
                if (
                    cel_orig.fill
                    and cel_orig.fill.fill_type == "solid"
                    and cel_orig.fill.start_color
                    and cel_orig.fill.start_color.type == "rgb"
                    and cel_orig.fill.start_color.rgb not in (None, "00000000", "FFFFFFFF")
                ):
                    cor_escura = _escurecer_cor_hex(cel_orig.fill.start_color.rgb)
                    cel_baixo.fill = openpyxl.styles.PatternFill(
                        start_color=cor_escura, end_color=cor_escura, fill_type="solid"
                    )
                cel_baixo.border = copy.copy(cel_orig.border)
                cel_baixo.alignment = copy.copy(cel_orig.alignment)
                cel_baixo.number_format = cel_orig.number_format
                cel_baixo.protection = copy.copy(cel_orig.protection)

            if c != col and isinstance(cel_orig.value, str):
                txt_limpo = cel_orig.value.strip()
                if txt_limpo and not txt_limpo.startswith("=") and not _RE_SO_MOEDA.fullmatch(txt_limpo):
                    colunas_texto.append(c)

        if not colunas_texto and col > 1:
            colunas_texto.append(1)

        for c_txt in colunas_texto:
            sheet_alvo.cell(row=lin, column=c_txt).value = txt_lin_orig
            sheet_alvo.cell(row=lin + 1, column=c_txt).value = txt_lin_baixo

        if novo_valor is not None:
            cel_val = sheet_alvo.cell(row=lin + 1, column=col)
            if isinstance(cel_val.value, str) and not cel_val.value.strip().startswith("="):
                tem_rs = ("R$" in cel_val.value) or ("R$" in str(alt.get("texto_original", "")))
                cel_val.value = formatar_moeda_brl(novo_valor, com_simbolo=tem_rs)
            else:
                cel_val.value = novo_valor
                if not cel_val.number_format or cel_val.number_format == "General":
                    cel_val.number_format = "R$ #,##0.00"

        if txt_lin_obs:
            sheet_alvo.cell(row=lin + 2, column=(colunas_texto[0] if colunas_texto else 1)).value = txt_lin_obs

        for min_r, min_c, max_r, max_c in novos_merges:
            sheet_alvo.merge_cells(
                start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c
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
        *(str(arq) for arq in lista_arquivos),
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
    ## Extrai texto das abas para o fallback em ReportLab reaproveitando ler_celulas_planilha. ##
    abas_estrut = ler_celulas_planilha(caminho)
    abas_saida = []
    for aba in abas_estrut:
        linhas = []
        for lin in range(1, aba["max_linha"] + 1):
            vals = [aba["celulas"].get((lin, c), {}).get("texto", "") for c in range(1, aba["max_coluna"] + 1)]
            while vals and vals[-1] == "":
                vals.pop()
            if vals:
                linhas.append(vals)
        abas_saida.append((aba["nome_aba"], linhas))
    return abas_saida


def gerar_pdfs_reportlab(lista_arquivos, pasta_saida):
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib import colors
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
        from reportlab.lib.styles import getSampleStyleSheet
    except ImportError as e:
        raise RuntimeError(
            "LibreOffice/Excel não foram encontrados e a biblioteca 'reportlab' não está instalada."
        ) from e

    styles = getSampleStyleSheet()
    estilo_celula = styles["Normal"]
    estilo_celula.fontSize = 8
    estilo_celula.leading = 10

    for arq in lista_arquivos:
        caminho_pdf = pasta_saida / f"{arq.stem}.pdf"
        doc = SimpleDocTemplate(
            str(caminho_pdf),
            pagesize=landscape(A4),
            leftMargin=20, rightMargin=20, topMargin=20, bottomMargin=20,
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


# --- LEITURA DE CÉLULAS E COORDENADAS DA PLANILHA (.ODS E .XLSX) ---

def indice_para_coluna(col_idx):
    resultado = ""
    n = int(col_idx)
    while n > 0:
        n, resto = divmod(n - 1, 26)
        resultado = chr(65 + resto) + resultado
    return resultado


def coluna_para_indice(col_str):
    limpo = col_str.strip().upper()
    if not limpo or not limpo.isalpha():
        raise ValueError(f"Coluna inválida: '{col_str}'")
    resultado = 0
    for ch in limpo:
        resultado = resultado * 26 + (ord(ch) - 64)
    return resultado


def indices_para_coordenada(linha, coluna):
    return f"{indice_para_coluna(coluna)}{int(linha)}"


def coordenada_para_indices(coord_str):
    limpo = coord_str.strip().upper().replace("$", "")
    m = _RE_COORD.fullmatch(limpo)
    if not m:
        raise ValueError("Use o formato ColunaLinha (ex: E86, F40).")
    col_str, lin_str = m.groups()
    linha, coluna = int(lin_str), coluna_para_indice(col_str)
    if linha < 1 or coluna < 1:
        raise ValueError("Linha e coluna devem ser maiores que zero.")
    return linha, coluna


def ler_celulas_planilha(caminho_original):
    ## Lê todas as abas e células não-vazias de .ods ou .xlsx preservando coordenadas reais (1-based). ##
    ext = caminho_original.suffix.lower()
    abas = []

    if ext == ".xlsx":
        openpyxl = _importar_openpyxl()
        wb = openpyxl.load_workbook(caminho_original, data_only=True, read_only=True)
        try:
            for sheet in wb.worksheets:
                celulas = {}
                max_lin = 0
                max_col = 0
                for lin, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                    for col, val in enumerate(row, start=1):
                        if val is None or str(val).strip() == "":
                            continue
                        num = _converter_texto_moeda(val)
                        texto = str(val).strip()
                        celulas[(lin, col)] = {
                            "coord": indices_para_coordenada(lin, col),
                            "linha": lin,
                            "coluna": col,
                            "texto": texto,
                            "valor": num,
                        }
                        if lin > max_lin:
                            max_lin = lin
                        if col > max_col:
                            max_col = col
                abas.append({
                    "nome_aba": sheet.title,
                    "max_linha": max(max_lin, 1),
                    "max_coluna": max(max_col, 1),
                    "celulas": celulas,
                })
        finally:
            wb.close()

    elif ext == ".ods":
        with zipfile.ZipFile(caminho_original, "r") as z:
            root_xml = ET.fromstring(z.read("content.xml"))

        attr_tname = f"{{{_NS_TABLE}}}name"
        attr_rep_lin = f"{{{_NS_TABLE}}}number-rows-repeated"
        attr_rep_col = f"{{{_NS_TABLE}}}number-columns-repeated"
        attr_val = f"{{{_NS_OFFICE}}}value"
        attr_type = f"{{{_NS_OFFICE}}}value-type"

        for tabela in root_xml.findall(".//table:table", _ODS_NS_MAP):
            nome_aba = tabela.attrib.get(attr_tname, "Planilha")
            celulas = {}
            max_lin = 0
            max_col = 0
            lin_atual = 1

            for linha_elem in tabela.findall("table:table-row", _ODS_NS_MAP):
                rep_linha = int(linha_elem.attrib.get(attr_rep_lin, 1))
                col_atual = 1
                celulas_desta_linha = []

                for celula in linha_elem:
                    if not (celula.tag.endswith("table-cell") or celula.tag.endswith("covered-table-cell")):
                        continue
                    rep_col = int(celula.attrib.get(attr_rep_col, 1))
                    paragrafos = ["".join(p.itertext()) for p in celula.findall("text:p", _ODS_NS_MAP)]
                    texto_cel = "\n".join(paragrafos).strip() if paragrafos else ""
                    val_attr = celula.attrib.get(attr_val)
                    val_type = celula.attrib.get(attr_type, "")

                    if not texto_cel and val_attr is None:
                        col_atual += rep_col
                        continue

                    if val_attr is not None and val_type in ("float", "currency", "percentage"):
                        num = _converter_texto_moeda(val_attr)
                    else:
                        num = _converter_texto_moeda(texto_cel)

                    if not texto_cel and num is not None:
                        texto_cel = formatar_moeda_brl(num) if val_type == "currency" else str(num)

                    for c_off in range(min(rep_col, 25)):
                        celulas_desta_linha.append((col_atual + c_off, texto_cel, num))
                    col_atual += rep_col

                if celulas_desta_linha:
                    for r_off in range(min(rep_linha, 25)):
                        lin_real = lin_atual + r_off
                        for col_real, texto_cel, num in celulas_desta_linha:
                            celulas[(lin_real, col_real)] = {
                                "coord": indices_para_coordenada(lin_real, col_real),
                                "linha": lin_real,
                                "coluna": col_real,
                                "texto": texto_cel,
                                "valor": num,
                            }
                            if lin_real > max_lin:
                                max_lin = lin_real
                            if col_real > max_col:
                                max_col = col_real

                lin_atual += rep_linha

            abas.append({
                "nome_aba": nome_aba,
                "max_linha": max(max_lin, 1),
                "max_coluna": max(max_col, 1),
                "celulas": celulas,
            })

    return abas


def obter_contexto_linha(aba_dict, linha, col_alvo=None):
    ## Retorna os textos descritivos presentes na mesma linha da célula (ex: 'TOTAL MENSAL'). ##
    partes = []
    celulas = aba_dict["celulas"]
    for c in range(1, aba_dict["max_coluna"] + 1):
        if col_alvo is not None and c == col_alvo:
            continue
        info = celulas.get((linha, c))
        if not info:
            continue
        txt = info["texto"].replace("\n", " ").strip()
        if not txt or (info["valor"] is not None and _RE_SO_MOEDA.fullmatch(txt)):
            continue
        partes.append(txt)
    return " | ".join(partes) if partes else f"Linha {linha}"


def encontrar_candidatos_total(abas):
    ## Retorna (lista_totais, lista_todos_numericos, melhor_padrao). ##
    palavras_alta = ("TOTAL MENSAL", "TOTAL GERAL", "VALOR TOTAL", "VALOR MENSAL", "LIQUIDO")
    palavras_media = ("TOTAL", "SUBTOTAL", "RESUMO", "CUSTO", "VALOR")

    todos_numericos = []
    apenas_totais = []

    for idx_aba, aba in enumerate(abas):
        for (lin, col), info in sorted(aba["celulas"].items()):
            val = info["valor"]
            if val is None or val <= 0:
                continue
            desc = obter_contexto_linha(aba, lin, col)
            desc_norm = normalizar_texto(desc)
            txt_cel = info["texto"].strip()
            parece_moeda = ("R$" in txt_cel) or ("," in txt_cel) or (val >= 50)

            if any(p in desc_norm for p in palavras_alta):
                prioridade = 1
            elif any(p in desc_norm for p in palavras_media):
                prioridade = 2
            else:
                prioridade = 3

            item = {
                "idx_aba": idx_aba,
                "nome_aba": aba["nome_aba"],
                "coord": info["coord"],
                "linha": lin,
                "coluna": col,
                "texto": txt_cel,
                "valor": val,
                "descricao": desc,
                "prioridade": prioridade,
            }
            if prioridade in (1, 2):
                apenas_totais.append(item)
            if parece_moeda or prioridade in (1, 2):
                todos_numericos.append(item)

    p1 = [x for x in apenas_totais if x["prioridade"] == 1]
    melhor_padrao = (p1 or apenas_totais or todos_numericos or [None])[-1]
    return apenas_totais, todos_numericos, melhor_padrao


def detectar_sugestoes_por_aba(abas):
    ## Sugere inicialmente até 1 célula de Total por aba (quando encontrada). ##
    apenas_totais, _, melhor_geral = encontrar_candidatos_total(abas)
    por_aba = {}
    for item in apenas_totais:
        idx = item["idx_aba"]
        if idx not in por_aba or item["prioridade"] <= por_aba[idx]["prioridade"]:
            por_aba[idx] = item
    if not por_aba and melhor_geral:
        por_aba[melhor_geral["idx_aba"]] = melhor_geral
    return por_aba


def extrair_valor_mensal_planilha(caminho_original, valor_padrao=1000.0):
    ## Lê o valor de 'TOTAL MENSAL' ou 'TOTAL GERAL' reutilizando ler_celulas_planilha. ##
    try:
        abas = ler_celulas_planilha(caminho_original)
        _, _, melhor = encontrar_candidatos_total(abas)
        if melhor and melhor["valor"] > 0:
            return float(melhor["valor"]), f"Planilha ({melhor['descricao']})"
    except Exception:
        pass
    return float(valor_padrao), f"Valor base padrão ({formatar_moeda_brl(valor_padrao)})"


# --- CÁLCULO DE COBRANÇA (MÊS CHEIO X MÊS QUEBRADO) ---

def calcular_cobranca_mes(ano, mes, data_inicio, data_fim, valor_mensal):
    ##
    # - Fevereiro (mes == 2): base de 28 dias.
    # - Demais meses: base de 30 dias (dia 31 não é cobrado em mês quebrado).
    # - Mês cheio: 100% do valor_mensal; Mês quebrado: (valor_mensal / dias_base) * dias_cobrados.
    ##
    dias_base = 28 if mes == 2 else 30
    dia_ini = data_inicio.day if (ano, mes) == (data_inicio.year, data_inicio.month) else 1
    dia_fim = min(data_fim.day, dias_base) if (ano, mes) == (data_fim.year, data_fim.month) else dias_base

    dias_cobrados = 0 if dia_ini > dia_fim else (dia_fim - dia_ini) + 1
    eh_mes_cheio = dias_cobrados >= dias_base
    if eh_mes_cheio:
        dias_cobrados = dias_base
        valor_cobrado = float(valor_mensal)
    else:
        valor_cobrado = (float(valor_mensal) / dias_base) * dias_cobrados

    return {
        "ano": ano,
        "mes": mes,
        "sigla_mes": MESES[mes - 1][0],
        "nome_mes": MESES[mes - 1][1],
        "dias_base": dias_base,
        "dia_ini": dia_ini,
        "dia_fim": dia_fim,
        "dias_cobrados": dias_cobrados,
        "eh_mes_cheio": eh_mes_cheio,
        "valor_mensal": float(valor_mensal),
        "valor_cobrado": valor_cobrado,
    }


def imprimir_simulacao_cobranca(data_inicio, data_fim, valor_mensal, origem_valor="Simulação"):
    ## Imprime no terminal o detalhamento do valor cobrado mês a mês. ##
    print("\n" + "=" * 78)
    print("CÁLCULO DE COBRANÇA POR PERÍODO")
    print("=" * 78)
    print(f"Período: {data_inicio.strftime('%d/%m/%Y')} até {data_fim.strftime('%d/%m/%Y')}")
    print(f"Valor mensal cheio considerado: {formatar_moeda_brl(valor_mensal)} ({origem_valor})")
    print("-" * 78)
    print(f"{'MÊS/ANO':<12} | {'TIPO':<14} | {'DIAS COBRADOS':<26} | {'VALOR A COBRAR':>16}")
    print("-" * 78)

    total_mes_inicio = data_inicio.year * 12 + (data_inicio.month - 1)
    total_mes_fim = data_fim.year * 12 + (data_fim.month - 1)
    soma_total = 0.0

    for total_mes in range(total_mes_inicio, total_mes_fim + 1):
        ano, mes = total_mes // 12, (total_mes % 12) + 1
        info = calcular_cobranca_mes(ano, mes, data_inicio, data_fim, valor_mensal)
        soma_total += info["valor_cobrado"]

        ref = f"{info['sigla_mes']}/{ano}"
        tipo = "MÊS CHEIO" if info["eh_mes_cheio"] else "MÊS QUEBRADO"
        if info["dias_cobrados"] > 0:
            detalhe_dias = f"{info['dias_cobrados']}/{info['dias_base']} dias (dia {info['dia_ini']:02d} ao {info['dia_fim']:02d})"
        else:
            detalhe_dias = f"0/{info['dias_base']} dias"
        print(f"{ref:<12} | {tipo:<14} | {detalhe_dias:<26} | {formatar_moeda_brl(info['valor_cobrado']):>16}")

    print("-" * 78)
    print(f"{'TOTAL ACUMULADO NO PERÍODO:':<58} | {formatar_moeda_brl(soma_total):>16}")
    print("=" * 78 + "\n")


# --- PROCESSAMENTO DO PERÍODO (PLANILHAS E PDFS) ---

def processar_periodo(
    caminho_original,
    info_arquivo,
    data_inicio,
    data_fim,
    callback_progresso=None,
    celula_alvo=None,
    alterar_planilha=False,
):
    ## Gera as planilhas e PDFs faltantes para todos os meses entre data_inicio e data_fim. ##
    extensao = caminho_original.suffix.lower()
    if extensao not in (".ods", ".xlsx"):
        raise ValueError(f"Formato '{extensao}' não suportado.")

    lista_celulas_alvo = [
        c for c in _normalizar_lista_alteracoes(celula_alvo)
        if c and c.get("valor") is not None
    ]

    if lista_celulas_alvo:
        for c in lista_celulas_alvo:
            aba_str = f"Aba '{c.get('nome_aba', '')}' - " if c.get("nome_aba") else ""
            desc_str = f" [{c.get('descricao')}]" if c.get("descricao") else ""
            imprimir_simulacao_cobranca(
                data_inicio, data_fim, float(c["valor"]), f"{aba_str}Célula {c['coord']}{desc_str}"
            )
    else:
        valor_mensal, origem_valor = extrair_valor_mensal_planilha(caminho_original)
        imprimir_simulacao_cobranca(data_inicio, data_fim, valor_mensal, origem_valor)

    caminho_orig_resolvido = caminho_original.resolve()
    diretorio_original = caminho_original.parent
    nome_var = info_arquivo["nome_var"]
    ano_original = info_arquivo["ano_original"]
    indice_inicial = info_arquivo["indice_inicial"]
    mes_original = info_arquivo["mes_original"]
    outro_nome_var = info_arquivo["outro_nome_var"]

    pasta_ex_atual, base_exercicios = localizar_exercicio_atual(caminho_original, ano_original)
    _, mapa_meses_atual = obter_pasta_pdfs(pasta_ex_atual)

    mapas_meses_por_ano = {ano_original: mapa_meses_atual}
    pastas_planilhas_por_ano = {ano_original: diretorio_original}

    itens_para_pdf = []
    caminhos_pdf_agendados = set()

    def agendar_pdf_se_necessario(caminho_planilha, idx_mes, ano_ref):
        chave = caminho_planilha.resolve()
        if chave not in caminhos_pdf_agendados:
            caminhos_pdf_agendados.add(chave)
            itens_para_pdf.append((caminho_planilha, idx_mes, ano_ref))

    pdf_original = mapa_meses_atual[indice_inicial] / f"{caminho_original.stem}.pdf"
    if not pdf_original.exists():
        agendar_pdf_se_necessario(caminho_original, indice_inicial, ano_original)

    # Carrega a matriz .ods 1 única vez em memória para evitar reabrir/descompactar o ZIP a cada mês
    matriz_ods_memoria = _carregar_matriz_ods_em_memoria(caminho_original) if extensao == ".ods" else None

    arquivos_criados = 0
    arquivos_pulados = 0
    total_mes_inicio = data_inicio.year * 12 + (data_inicio.month - 1)
    total_mes_fim = data_fim.year * 12 + (data_fim.month - 1)

    for total_mes in range(total_mes_inicio, total_mes_fim + 1):
        if callback_progresso:
            callback_progresso()

        novo_ano = total_mes // 12
        novo_idx_mes = total_mes % 12
        nova_sigla, novo_mes = MESES[novo_idx_mes]

        if novo_ano not in pastas_planilhas_por_ano:
            pasta_ex_novo = obter_pasta_exercicio(base_exercicios, novo_ano)
            pastas_planilhas_por_ano[novo_ano] = obter_pasta_planilha_novo_ano(
                pasta_ex_novo, nome_var, outro_nome_var
            )
            _, mapas_meses_por_ano[novo_ano] = obter_pasta_pdfs(pasta_ex_novo)

        info_mes_atual = calcular_cobranca_mes(novo_ano, novo_idx_mes + 1, data_inicio, data_fim, 1.0)
        sufixo_dias = "" if info_mes_atual["eh_mes_cheio"] else f" {info_mes_atual['dias_cobrados']}dias"
        novo_nome = f"{nome_var} - {nova_sigla} - {novo_ano}_{outro_nome_var}{sufixo_dias}{extensao}"
        novo_caminho = pastas_planilhas_por_ano[novo_ano] / novo_nome

        pasta_destino_mes = mapas_meses_por_ano[novo_ano][novo_idx_mes]
        caminho_pdf_esperado = pasta_destino_mes / f"{novo_caminho.stem}.pdf"

        # Se for a própria planilha base selecionada, não altera o arquivo original
        if novo_caminho.resolve() == caminho_orig_resolvido:
            if not caminho_pdf_esperado.exists():
                agendar_pdf_se_necessario(novo_caminho, novo_idx_mes, novo_ano)
            continue

        # Checa se a planilha já existe; se existir, não altera e segue para o próximo
        if novo_caminho.exists():
            arquivos_pulados += 1
            if not caminho_pdf_esperado.exists():
                agendar_pdf_se_necessario(novo_caminho, novo_idx_mes, novo_ano)
            continue

        alteracoes_mes = []
        if alterar_planilha and lista_celulas_alvo:
            texto_baixo_mes = formatar_texto_linha_baixo(
                linha_de_baixo, novo_ano, novo_idx_mes + 1, data_inicio, data_fim
            )
            obs_mes = (
                formatar_texto_observacao(
                    linha_observacao, data_inicio, data_fim, dias_cobrados=info_mes_atual["dias_cobrados"]
                )
                if (total_mes == total_mes_fim and not info_mes_atual["eh_mes_cheio"])
                else None
            )
            fator_mes = info_mes_atual["valor_cobrado"]  # 1.0 se cheio, ou (dias / base) se quebrado
            for c in lista_celulas_alvo:
                alteracoes_mes.append({
                    "idx_aba": c.get("idx_aba", 0),
                    "linha": c["linha"],
                    "coluna": c["coluna"],
                    "novo_valor": float(c["valor"]) * fator_mes,
                    "texto_original": c.get("texto", ""),
                    "texto_linha_original": linha_original,
                    "texto_linha_baixo": texto_baixo_mes,
                    "texto_linha_observacao": obs_mes,
                })

        try:
            if extensao == ".ods":
                _salvar_ods_de_matriz(
                    matriz_ods_memoria, novo_caminho, mes_original, novo_mes,
                    ano_original, novo_ano, alteracao_celula=alteracoes_mes,
                )
            else:
                duplicar_xlsx(
                    caminho_original, novo_caminho, mes_original, novo_mes,
                    ano_original, novo_ano, alteracao_celula=alteracoes_mes,
                )
        except Exception as e:
            raise RuntimeError(f"Erro ao criar o arquivo {novo_nome}:\n{e}") from e

        arquivos_criados += 1
        if not caminho_pdf_esperado.exists():
            agendar_pdf_se_necessario(novo_caminho, novo_idx_mes, novo_ano)

    # Gera os PDFs necessários em pasta temporária e distribui nas pastas de cada mês/ano
    lista_planilhas = [arq for arq, _, _ in itens_para_pdf]
    metodo_usado = "Nenhum PDF precisou ser gerado (todos já existiam)"
    pdfs_movidos = 0

    if lista_planilhas:
        if callback_progresso:
            callback_progresso()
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

            if metodo_usado is None and gerar_pdfs_excel(lista_planilhas, pasta_temp):
                metodo_usado = "Microsoft Excel (formatação original mantida)"

            if metodo_usado is None:
                try:
                    gerar_pdfs_reportlab(lista_planilhas, pasta_temp)
                    metodo_usado = "Modo simplificado (sem Office/LibreOffice instalado)"
                except Exception as e:
                    raise RuntimeError(
                        f"As planilhas foram criadas, mas não foi possível gerar os PDFs:\n{e}"
                    ) from e

            for arq_planilha, idx_mes, ano_item in itens_para_pdf:
                pdf_gerado = pasta_temp / f"{arq_planilha.stem}.pdf"
                if pdf_gerado.exists():
                    pasta_destino_mes = mapas_meses_por_ano[ano_item][idx_mes]
                    shutil.move(str(pdf_gerado), str(pasta_destino_mes / pdf_gerado.name))
                    pdfs_movidos += 1

    return {
        "extensao": extensao,
        "arquivos_criados": arquivos_criados,
        "arquivos_pulados": arquivos_pulados,
        "pdfs_movidos": pdfs_movidos,
        "metodo_usado": metodo_usado,
    }

if __name__ == "__main__":
    from interface import iniciar_interface
    iniciar_interface()
