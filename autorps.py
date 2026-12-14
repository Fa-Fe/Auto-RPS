from pathlib import Path
from datetime import date, datetime
from functools import lru_cache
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
linha_original = "TOTAL MENSAL"
linha_de_baixo = "TOTAL À FATURAR"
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
_RE_SEP_DATA = re.compile(r"[/\-.]")
_RE_NAO_NUM_MOEDA = re.compile(r"[^\d,.\-]")
_RE_SO_MOEDA = re.compile(r"[R$\s\d.,\-]+")
_RE_SUFIXO_DIAS = re.compile(r"\s+\d+\s*dias?$", re.IGNORECASE)
_RE_XMLNS = re.compile(r'xmlns:([a-zA-Z0-9_\-]+)="([^"]+)"')
_RE_DOC_ROOT = re.compile(r"<office:document-(?:content|styles)\b[^>]*>")
_RE_ISO_DATA = re.compile(r"^(\d{4})-(\d{2})-(\d{2})(.*)$")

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


def formatar_moeda_brl(valor):
    ## Formata float no padrão brasileiro (ex: 'R$ 1.234,56'). ##
    num_fmt = f"{float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {num_fmt}"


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


@lru_cache(maxsize=32)
def _indice_mes_por_nome(nome_mes):
    alvo = normalizar_texto(nome_mes)
    for idx, (sigla, nome) in enumerate(MESES, start=1):
        if normalizar_texto(nome) == alvo or sigla == alvo:
            return idx
    return None


@lru_cache(maxsize=32)
def _regex_mes(mes_antigo):
    padrao = re.escape(mes_antigo).replace("ç", "[çc]").replace("Ç", "[ÇC]")
    return re.compile(rf"(?<![A-Za-zÀ-ÿ]){padrao}(?![A-Za-zÀ-ÿ])", re.IGNORECASE)


@lru_cache(maxsize=32)
def _regex_sigla_ano(sigla_antiga, ano_antigo):
    ano2 = f"{int(ano_antigo) % 100:02d}"
    return re.compile(
        rf"(?<![A-Za-zÀ-ÿ])({re.escape(sigla_antiga)})(\s*[/\-]\s*)({int(ano_antigo)}|{ano2})\b",
        re.IGNORECASE,
    )


@lru_cache(maxsize=32)
def _regex_ano(ano_antigo):
    return re.compile(rf"(?<!\d){int(ano_antigo)}(?!\d)")


_RE_ANTES_MES_EXTENSO = re.compile(
    r"(?<![A-Za-zÀ-ÿ])(?:janeiro|fevereiro|mar[çc]o|abril|maio|junho|julho|agosto|"
    r"setembro|outubro|novembro|dezembro)(?:\s*(?:[/\-]|de)\s*|\s+)$",
    re.IGNORECASE,
)
_RE_ANTES_MES_SIGLA = re.compile(
    r"(?<![A-Za-zÀ-ÿ])(?:jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)(?:\s*[/\-]\s*|\s+)$",
    re.IGNORECASE,
)
_RE_ANTES_PALAVRA_ANO = re.compile(
    r"(?<![A-Za-zÀ-ÿ])(?:exerc[ií]cio|ano(?:\s*[- ]\s*base|\s+de)?|"
    r"compet[eê]ncia|refer[eê]ncia|referente(?:\s+a)?)\s*[:/\-]?\s*$",
    re.IGNORECASE,
)
_RE_ANTES_DATA_COMPLETA = re.compile(
    r"(?<!\d)(?:0?[1-9]|[12]\d|3[01])([/\-.])(?:0?[1-9]|1[0-2])\1$"
)
_RE_ANTES_COMPETENCIA_MM = re.compile(
    r"(?<!\d)(?:0?[1-9]|1[0-2])\s*/\s*$"
)
_RE_PREFIXO_DOCUMENTO = re.compile(
    r"(?:(?<![A-Za-zÀ-ÿ])(?:contrato|processo|ata|termo(?:\s+aditivo)?|aditivo|aditamento|"
    r"portaria|edital|preg[aã]o|licita[çc][aã]o|of[ií]cio|memorando|protocolo|conv[eê]nio|"
    r"decreto|lei|resolu[çc][aã]o|nota\s+fiscal|ordem\s+de\s+servi[çc]o|ct|arp|pae|os|ne|nf)"
    r"(?:\s+(?:n[º°o\.]*|num\.?|n[úu]mero))?"
    r"|(?<![A-Za-zÀ-ÿ])(?:n[º°]\.?|n\.?))\s*[:\-]?\s*$",
    re.IGNORECASE,
)


def _deve_substituir_ano(antes, depois, texto_completo, ano_antigo):
    ## Decide se uma ocorrência de `ano_antigo` é competência/data/exercício (True) ou documento/contrato (False). ##
    if depois and depois[0] == "," and len(depois) > 1 and depois[1].isdigit():
        return False

    if texto_completo.strip() == str(ano_antigo):
        return True

    if (
        _RE_ANTES_MES_EXTENSO.search(antes)
        or _RE_ANTES_MES_SIGLA.search(antes)
        or _RE_ANTES_PALAVRA_ANO.search(antes)
        or _RE_ANTES_DATA_COMPLETA.search(antes)
    ):
        return True

    m_mm = _RE_ANTES_COMPETENCIA_MM.search(antes)
    if m_mm:
        prefixo = antes[:m_mm.start()]
        if not prefixo.endswith(("/", "-")) and not _RE_PREFIXO_DOCUMENTO.search(prefixo):
            return True

    return False


def _aplicar_caixa(modelo, destino):
    if modelo.isupper():
        return destino.upper()
    if modelo[0].isupper():
        return destino.capitalize()
    return destino.lower()


def substituir_mes_e_ano(texto, mes_antigo, mes_novo, ano_antigo, ano_novo, contexto_anterior=""):
    ## Substitui mês e ano apenas em competências, datas e exercícios, preservando números de contrato/documento. ##
    idx_antigo = _indice_mes_por_nome(mes_antigo)
    idx_novo = _indice_mes_por_nome(mes_novo)

    if idx_antigo and idx_novo and (idx_antigo != idx_novo or ano_novo != ano_antigo):
        sigla_antiga = MESES[idx_antigo - 1][0]
        sigla_nova = MESES[idx_novo - 1][0]

        def repl_sigla_ano(match):
            s_enc, sep, a_enc = match.groups()
            nova_s = _aplicar_caixa(s_enc, sigla_nova)
            novo_a = f"{int(ano_novo) % 100:02d}" if len(a_enc) == 2 else str(ano_novo)
            return f"{nova_s}{sep}{novo_a}"

        texto = _regex_sigla_ano(sigla_antiga, ano_antigo).sub(repl_sigla_ano, texto)

    if mes_antigo.lower() != mes_novo.lower():
        texto = _regex_mes(mes_antigo).sub(lambda m: _aplicar_caixa(m.group(0), mes_novo), texto)

    if ano_novo != ano_antigo:
        ano_novo_str = str(ano_novo)
        texto_completo = contexto_anterior + texto

        def repl_ano(match):
            antes = contexto_anterior + texto[:match.start()]
            depois = texto[match.end():]
            if _deve_substituir_ano(antes, depois, texto_completo, ano_antigo):
                return ano_novo_str
            return match.group(0)

        texto = _regex_ano(ano_antigo).sub(repl_ano, texto)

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

    if len(apenas_digitos) == 8 and (limpo.isdigit() or not _RE_SEP_DATA.search(limpo)):
        return date(int(apenas_digitos[4:8]), int(apenas_digitos[2:4]), int(apenas_digitos[0:2]))

    partes = _RE_SEP_DATA.split(limpo)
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


def obter_pasta_pdfs(pasta_exercicio):
    ## Procura/cria a pasta '1 P. D. F' e garante as 12 subpastas mensais, retornando mapa_meses. ##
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
    return mapa_meses


def obter_pasta_planilha_novo_ano(pasta_exercicio, nome_pasta, outro_nome_pasta):
    ## Procura ou cria a estrutura Nome/nome_pasta dentro do EXERCÍCIO do novo ano. ##
    pasta_nome = encontrar_ou_criar_subpasta(pasta_exercicio, (nome_pasta,), nome_pasta)
    return encontrar_ou_criar_subpasta(pasta_nome, (outro_nome_pasta,), outro_nome_pasta)


# --- FORMATAÇÃO DE TEXTOS E CORES DAS LINHAS ---

def _substituir_variaveis(template, substituicoes):
    texto = str(template)
    for chave, valor in substituicoes:
        if chave in texto.lower():
            texto = re.sub(re.escape(chave), valor, texto, flags=re.IGNORECASE)
    return texto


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
    return _substituir_variaveis(
        template,
        (
            ("{data_inicio_mes}", data_ini_curta),
            ("{data_fim_mes}", data_fim_curta),
            ("{data_inicio_completa}", f"{data_ini_curta}/{ano:04d}"),
            ("{data_fim_completa}", f"{data_fim_curta}/{ano:04d}"),
        ),
    )


def formatar_texto_observacao(template, data_inicio, data_fim, dias_cobrados=None):
    ## Preenche na linha de observação (exibida apenas no último mês, se quebrado) os dias cobrados e datas. ##
    if not template:
        return None
    if dias_cobrados is None:
        dias_cobrados = calcular_dias_mes(data_fim.year, data_fim.month, data_inicio, data_fim)["dias_cobrados"]
    dias_str = str(int(dias_cobrados))
    return _substituir_variaveis(
        template,
        (
            ("{dias_cobrados}", dias_str),
            ("{dias}", dias_str),
            ("{data_inicio}", data_inicio.strftime("%d/%m/%Y")),
            ("{data_fim}", data_fim.strftime("%d/%m/%Y")),
        ),
    )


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
    ## Cria a linha de observação ("OBS: ...") abaixo da linha duplicada no .ods, sempre alinhada à esquerda. ##
    attr_table_style = f"{{{_NS_TABLE}}}style-name"
    attr_style_name = f"{{{_NS_STYLE}}}name"
    nome_estilo_obs = "ce_obs_esquerda"

    linha_obs = ET.Element(f"{{{_NS_TABLE}}}table-row")
    if attr_table_style in linha_referencia_elem.attrib:
        linha_obs.attrib[attr_table_style] = linha_referencia_elem.attrib[attr_table_style]

    cel_obs = ET.SubElement(linha_obs, f"{{{_NS_TABLE}}}table-cell")
    cel_obs.attrib[f"{{{_NS_OFFICE}}}value-type"] = "string"
    cel_obs.attrib[f"{{{_NS_CALCEXT}}}value-type"] = "string"

    auto_styles = root.find(f".//{{{_NS_OFFICE}}}automatic-styles")
    if auto_styles is not None:
        if not any(st.attrib.get(attr_style_name) == nome_estilo_obs for st in auto_styles.findall(f"{{{_NS_STYLE}}}style")):
            est_obs = ET.SubElement(auto_styles, f"{{{_NS_STYLE}}}style")
            est_obs.attrib[attr_style_name] = nome_estilo_obs
            est_obs.attrib[f"{{{_NS_STYLE}}}family"] = "table-cell"
            est_obs.attrib[f"{{{_NS_STYLE}}}parent-style-name"] = "Default"

            cell_props = ET.SubElement(est_obs, f"{{{_NS_STYLE}}}table-cell-properties")
            cell_props.attrib[f"{{{_NS_STYLE}}}text-align-source"] = "fix"
            cell_props.attrib[f"{{{_NS_FO}}}wrap-option"] = "no-wrap"
            cell_props.attrib[f"{{{_NS_STYLE}}}direction"] = "ltr"

            par_props = ET.SubElement(est_obs, f"{{{_NS_STYLE}}}paragraph-properties")
            par_props.attrib[f"{{{_NS_FO}}}text-align"] = "start"
            par_props.attrib[f"{{{_NS_FO}}}margin-left"] = "0cm"

        cel_obs.attrib[attr_table_style] = nome_estilo_obs

    ET.SubElement(cel_obs, f"{{{_NS_TEXT}}}p").text = texto_obs
    cel_vazia = ET.SubElement(linha_obs, f"{{{_NS_TABLE}}}table-cell")
    cel_vazia.attrib[f"{{{_NS_TABLE}}}number-columns-repeated"] = "1023"
    return linha_obs


def _coletar_slots_span(elem, run_atual):
    ## Coleta recursivamente (obj, attr) de texto dentro de um <text:span> preservando sub-spans. ##
    run_atual.append((elem, "text"))
    for sub in list(elem):
        if sub.tag.endswith("span"):
            _coletar_slots_span(sub, run_atual)
        else:
            run_atual.append((sub, "tail"))
    run_atual.append((elem, "tail"))


def _substituir_mes_e_ano_na_arvore_ods(root, mes_antigo, mes_novo, ano_antigo, ano_novo):
    ## Substitui mês/ano nos nomes de abas e em todos os <text:p> (incluindo <text:span> quebrados). ##
    alterou = False
    attr_tname = f"{{{_NS_TABLE}}}name"
    for tabela in root.iter(f"{{{_NS_TABLE}}}table"):
        nome = tabela.attrib.get(attr_tname)
        if nome:
            novo_nome = substituir_mes_e_ano(nome, mes_antigo, mes_novo, ano_antigo, ano_novo)
            if novo_nome != nome:
                tabela.attrib[attr_tname] = novo_nome
                alterou = True

    for p in root.iter(f"{{{_NS_TEXT}}}p"):
        runs = []
        run_atual = [(p, "text")]
        for ch in list(p):
            if ch.tag.endswith("span"):
                _coletar_slots_span(ch, run_atual)
            else:
                runs.append(run_atual)
                run_atual = [(ch, "tail")]
        runs.append(run_atual)

        alterou_p = False
        contexto_anterior = ""
        for run in runs:
            texto_unido = "".join(getattr(obj, attr) or "" for obj, attr in run)
            if texto_unido:
                texto_novo = substituir_mes_e_ano(
                    texto_unido, mes_antigo, mes_novo, ano_antigo, ano_novo,
                    contexto_anterior=contexto_anterior,
                )
                if texto_novo != texto_unido:
                    slot_destino = next(((o, a) for o, a in run if getattr(o, a)), run[0])
                    for obj, attr in run:
                        setattr(obj, attr, texto_novo if (obj, attr) == slot_destino else None)
                    alterou = True
                    alterou_p = True
                contexto_anterior += texto_novo + " "
            else:
                contexto_anterior += " "

        if alterou_p:
            for ch in list(p):
                if ch.tag.endswith("span") and not (ch.text or ch.tail or len(ch)):
                    p.remove(ch)

    return alterou


def _atualizar_celulas_data_ods(root, mes_antigo, mes_novo, ano_antigo, ano_novo):
    ## Atualiza células .ods do tipo data (office:date-value) cujo mês/ano coincide com o arquivo base. ##
    idx_antigo = _indice_mes_por_nome(mes_antigo)
    idx_novo = _indice_mes_por_nome(mes_novo)
    if not idx_antigo or not idx_novo or (idx_antigo == idx_novo and ano_antigo == ano_novo):
        return False

    attr_date = f"{{{_NS_OFFICE}}}date-value"
    padrao_mm_aaaa = f"{idx_antigo:02d}/{int(ano_antigo):04d}"
    novo_mm_aaaa = f"{idx_novo:02d}/{int(ano_novo):04d}"
    padrao_mm_aa = f"{idx_antigo:02d}/{int(ano_antigo) % 100:02d}"
    novo_mm_aa = f"{idx_novo:02d}/{int(ano_novo) % 100:02d}"

    alterou = False
    for cel in root.iter(f"{{{_NS_TABLE}}}table-cell"):
        val_data = cel.attrib.get(attr_date)
        if not val_data:
            continue
        m = _RE_ISO_DATA.match(val_data)
        if not m:
            continue
        y_s, m_s, d_s, resto = m.groups()
        if int(y_s) == int(ano_antigo) and int(m_s) == idx_antigo:
            dia_ant = int(d_s)
            dia_novo = min(dia_ant, calendar.monthrange(int(ano_novo), idx_novo)[1])
            cel.attrib[attr_date] = f"{int(ano_novo):04d}-{idx_novo:02d}-{dia_novo:02d}{resto}"
            padrao_dd_mm_aaaa = f"{dia_ant:02d}/{padrao_mm_aaaa}"
            novo_dd_mm_aaaa = f"{dia_novo:02d}/{novo_mm_aaaa}"
            for p in cel.findall(f"{{{_NS_TEXT}}}p"):
                txt = "".join(p.itertext())
                novo_txt = (
                    txt.replace(padrao_dd_mm_aaaa, novo_dd_mm_aaaa)
                    .replace(padrao_mm_aaaa, novo_mm_aaaa)
                    .replace(padrao_mm_aa, novo_mm_aa)
                )
                if novo_txt != txt:
                    _definir_texto_celula_ods(cel, novo_txt)
            alterou = True
    return alterou


def _processar_xml_ods(texto_xml, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracoes_celulas=None):
    ##
    # Substitui mês/ano (inclusive em <text:span> quebrados e células de data) e, quando houver
    # alterações de mês quebrado, duplica a linha com tom mais escuro, fórmula proporcional e OBS.
    ##
    lista_alt = _normalizar_lista_alteracoes(alteracoes_celulas)
    precisa_xml = (
        bool(lista_alt)
        or (ano_novo != ano_antigo)
        or ("<text:span" in texto_xml)
        or ("office:date-value=" in texto_xml)
    )
    if not precisa_xml:
        return substituir_mes_e_ano(texto_xml, mes_antigo, mes_novo, ano_antigo, ano_novo)

    match_cabecalho = _RE_DOC_ROOT.search(texto_xml)
    cabecalho_original = match_cabecalho.group(0) if match_cabecalho else None

    for prefixo, uri in _RE_XMLNS.findall(texto_xml):
        ET.register_namespace(prefixo, uri)

    root = ET.fromstring(texto_xml.encode("utf-8"))
    mudou_datas = _atualizar_celulas_data_ods(root, mes_antigo, mes_novo, ano_antigo, ano_novo)
    mudou_textos = _substituir_mes_e_ano_na_arvore_ods(root, mes_antigo, mes_novo, ano_antigo, ano_novo)
    usou_formula_of = False

    if not lista_alt and not mudou_textos and not mudou_datas:
        return texto_xml

    if lista_alt:
        tabelas = root.findall(f".//{{{_NS_TABLE}}}table")
        attr_rep_lin = f"{{{_NS_TABLE}}}number-rows-repeated"
        attr_formula = f"{{{_NS_TABLE}}}formula"
        attr_val = f"{{{_NS_OFFICE}}}value"
        attr_type = f"{{{_NS_OFFICE}}}value-type"
        attr_currency = f"{{{_NS_OFFICE}}}currency"
        attr_calcext_type = f"{{{_NS_CALCEXT}}}value-type"

        for alt in lista_alt:
            idx_aba = alt.get("idx_aba", 0)
            if not (0 <= idx_aba < len(tabelas)):
                continue

            tabela = tabelas[idx_aba]
            linha_alvo = int(alt["linha"])
            coluna_alvo = int(alt.get("coluna", 1))
            dias_cobrados = alt.get("dias_cobrados")
            dias_base = alt.get("dias_base")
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

                    # 2) Linha de baixo: texto de período, 1 tom mais escuro e fórmula proporcional
                    _atualizar_rotulo_texto_linha_ods(nova_linha_elem, coluna_alvo, txt_lin_baixo)
                    _aplicar_tom_mais_escuro_linha_ods(root, nova_linha_elem)

                    if dias_cobrados is not None and dias_base:
                        cel_val = _obter_celula_coluna_ods(nova_linha_elem, coluna_alvo)
                        if cel_val is not None:
                            for k in list(cel_val.attrib.keys()):
                                if k.endswith("formula") or k in (attr_val, attr_type, attr_currency, attr_calcext_type):
                                    del cel_val.attrib[k]
                            for filho in list(cel_val):
                                cel_val.remove(filho)

                            coord_orig = indices_para_coordenada(linha_alvo, coluna_alvo)
                            cel_val.attrib[attr_formula] = f"of:=[.{coord_orig}]*{int(dias_cobrados)}/{int(dias_base)}"
                            usou_formula_of = True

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
        if usou_formula_of and "xmlns:of=" not in cabecalho_original:
            cabecalho_original = cabecalho_original[:-1] + ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2">'
        xml_saida = _RE_DOC_ROOT.sub(cabecalho_original, xml_saida, count=1)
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
                alt_arquivo = lista_alt if info_orig.filename == "content.xml" else None
                texto = _processar_xml_ods(
                    dados, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracoes_celulas=alt_arquivo
                )
                zout.writestr(novo_info, texto.encode("utf-8"))
            else:
                zout.writestr(novo_info, dados)


def duplicar_xlsx(caminho_base, caminho_destino, mes_antigo, mes_novo, ano_antigo, ano_novo, alteracao_celula=None):
    openpyxl = _importar_openpyxl()
    lista_alt = _normalizar_lista_alteracoes(alteracao_celula)
    idx_antigo = _indice_mes_por_nome(mes_antigo)
    idx_novo = _indice_mes_por_nome(mes_novo)
    wb = openpyxl.load_workbook(caminho_base)

    for sheet in wb.worksheets:
        sheet.title = substituir_mes_e_ano(sheet.title, mes_antigo, mes_novo, ano_antigo, ano_novo)
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = substituir_mes_e_ano(
                        cell.value, mes_antigo, mes_novo, ano_antigo, ano_novo
                    )
                elif (
                    isinstance(cell.value, (date, datetime))
                    and idx_antigo
                    and idx_novo
                    and cell.value.year == int(ano_antigo)
                    and cell.value.month == idx_antigo
                ):
                    dia_novo = min(cell.value.day, calendar.monthrange(int(ano_novo), idx_novo)[1])
                    cell.value = cell.value.replace(year=int(ano_novo), month=idx_novo, day=dia_novo)

    for alt in lista_alt:
        idx_aba = alt.get("idx_aba", 0)
        if not (0 <= idx_aba < len(wb.worksheets)):
            continue

        sheet_alvo = wb.worksheets[idx_aba]
        lin = int(alt["linha"])
        col = int(alt.get("coluna", 1))
        dias_cobrados = alt.get("dias_cobrados")
        dias_base = alt.get("dias_base")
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

        if dias_cobrados is not None and dias_base:
            cel_val = sheet_alvo.cell(row=lin + 1, column=col)
            coord_orig = indices_para_coordenada(lin, col)
            cel_val.value = f"={coord_orig}*{int(dias_cobrados)}/{int(dias_base)}"
            if not cel_val.number_format or cel_val.number_format == "General":
                cel_val.number_format = "R$ #,##0.00"

        if txt_lin_obs:
            cel_obs = sheet_alvo.cell(row=lin + 2, column=(colunas_texto[0] if colunas_texto else 1))
            cel_obs.value = txt_lin_obs
            cel_obs.alignment = openpyxl.styles.Alignment(horizontal="left")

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


def indices_para_coordenada(linha, coluna):
    return f"{indice_para_coluna(coluna)}{int(linha)}"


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


def detectar_sugestoes_por_aba(abas):
    ## Sugere inicialmente até 1 célula de Total por aba (quando encontrada). ##
    palavras_alta = ("TOTAL MENSAL", "TOTAL GERAL", "VALOR TOTAL", "VALOR MENSAL", "LIQUIDO")
    palavras_media = ("TOTAL", "SUBTOTAL", "RESUMO", "CUSTO", "VALOR")

    por_aba = {}
    fallback_geral = None

    for idx_aba, aba in enumerate(abas):
        cache_linha = {}
        for (lin, col), info in sorted(aba["celulas"].items()):
            val = info["valor"]
            if val is None or val <= 0:
                continue

            if lin not in cache_linha:
                desc = obter_contexto_linha(aba, lin)
                desc_norm = normalizar_texto(desc)
                if any(p in desc_norm for p in palavras_alta):
                    prio = 1
                elif any(p in desc_norm for p in palavras_media):
                    prio = 2
                else:
                    prio = 3
                cache_linha[lin] = (desc, prio)

            desc, prioridade = cache_linha[lin]
            txt_cel = info["texto"].strip()

            if prioridade in (1, 2):
                atual = por_aba.get(idx_aba)
                if atual is None or prioridade <= atual["prioridade"]:
                    por_aba[idx_aba] = {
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
            elif ("R$" in txt_cel) or ("," in txt_cel) or (val >= 50):
                fallback_geral = {
                    "idx_aba": idx_aba,
                    "nome_aba": aba["nome_aba"],
                    "coord": info["coord"],
                    "linha": lin,
                    "coluna": col,
                    "texto": txt_cel,
                    "valor": val,
                    "descricao": desc,
                    "prioridade": 3,
                }

    if not por_aba and fallback_geral:
        por_aba[fallback_geral["idx_aba"]] = fallback_geral
    return por_aba


# --- CÁLCULO DE DIAS DO MÊS (MÊS CHEIO X MÊS QUEBRADO) ---

def calcular_dias_mes(ano, mes, data_inicio, data_fim):
    ##
    # - Fevereiro (mes == 2): base de 28 dias.
    # - Demais meses: base de 30 dias (dia 31 não é cobrado em mês quebrado).
    ##
    dias_base = 28 if mes == 2 else 30
    dia_ini = data_inicio.day if (ano, mes) == (data_inicio.year, data_inicio.month) else 1
    dia_fim = min(data_fim.day, dias_base) if (ano, mes) == (data_fim.year, data_fim.month) else dias_base

    dias_cobrados = 0 if dia_ini > dia_fim else (dia_fim - dia_ini) + 1
    eh_mes_cheio = dias_cobrados >= dias_base
    if eh_mes_cheio:
        dias_cobrados = dias_base

    return {
        "dias_base": dias_base,
        "dias_cobrados": dias_cobrados,
        "eh_mes_cheio": eh_mes_cheio,
    }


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
    ## Gera ou atualiza as planilhas e PDFs para todos os meses entre data_inicio e data_fim (preservando a planilha base). ##
    extensao = caminho_original.suffix.lower()
    if extensao not in (".ods", ".xlsx"):
        raise ValueError(f"Formato '{extensao}' não suportado.")

    lista_celulas_alvo = [
        c for c in _normalizar_lista_alteracoes(celula_alvo)
        if c and c.get("valor") is not None
    ]

    caminho_orig_resolvido = caminho_original.resolve()
    diretorio_original = caminho_original.parent
    nome_var = info_arquivo["nome_var"]
    ano_original = info_arquivo["ano_original"]
    indice_inicial = info_arquivo["indice_inicial"]
    mes_original = info_arquivo["mes_original"]
    outro_nome_var = info_arquivo["outro_nome_var"]

    pasta_ex_atual, base_exercicios = localizar_exercicio_atual(caminho_original, ano_original)
    mapa_meses_atual = obter_pasta_pdfs(pasta_ex_atual)

    mapas_meses_por_ano = {ano_original: mapa_meses_atual}
    pastas_planilhas_por_ano = {ano_original: diretorio_original}

    itens_para_pdf = []
    caminhos_pdf_agendados = set()

    def agendar_pdf(caminho_planilha, idx_mes, ano_ref):
        chave = caminho_planilha.resolve()
        if chave not in caminhos_pdf_agendados:
            caminhos_pdf_agendados.add(chave)
            itens_para_pdf.append((caminho_planilha, idx_mes, ano_ref))

    # Garante o PDF atualizado da planilha base (sem nunca alterar a planilha base em si)
    agendar_pdf(caminho_original, indice_inicial, ano_original)

    # Carrega a matriz .ods 1 única vez em memória para evitar reabrir/descompactar o ZIP a cada mês
    matriz_ods_memoria = _carregar_matriz_ods_em_memoria(caminho_original) if extensao == ".ods" else None

    arquivos_criados = 0
    arquivos_atualizados = 0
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
            mapas_meses_por_ano[novo_ano] = obter_pasta_pdfs(pasta_ex_novo)

        info_mes_atual = calcular_dias_mes(novo_ano, novo_idx_mes + 1, data_inicio, data_fim)
        sufixo_dias = "" if info_mes_atual["eh_mes_cheio"] else f" {info_mes_atual['dias_cobrados']}dias"
        novo_nome = f"{nome_var} - {nova_sigla} - {novo_ano}_{outro_nome_var}{sufixo_dias}{extensao}"
        novo_caminho = pastas_planilhas_por_ano[novo_ano] / novo_nome

        # Nunca altera a própria planilha base selecionada pelo usuário
        if novo_caminho.resolve() == caminho_orig_resolvido:
            agendar_pdf(novo_caminho, novo_idx_mes, novo_ano)
            continue

        ja_existia = novo_caminho.exists()

        alteracoes_mes = []
        if alterar_planilha and lista_celulas_alvo and not info_mes_atual["eh_mes_cheio"]:
            texto_baixo_mes = formatar_texto_linha_baixo(
                linha_de_baixo, novo_ano, novo_idx_mes + 1, data_inicio, data_fim
            )
            obs_mes = (
                formatar_texto_observacao(
                    linha_observacao, data_inicio, data_fim, dias_cobrados=info_mes_atual["dias_cobrados"]
                )
                if total_mes == total_mes_fim
                else None
            )
            dias_cobrados_mes = info_mes_atual["dias_cobrados"]
            dias_base_mes = info_mes_atual["dias_base"]
            for c in lista_celulas_alvo:
                alteracoes_mes.append({
                    "idx_aba": c.get("idx_aba", 0),
                    "linha": c["linha"],
                    "coluna": c["coluna"],
                    "dias_cobrados": dias_cobrados_mes,
                    "dias_base": dias_base_mes,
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

        if ja_existia:
            arquivos_atualizados += 1
        else:
            arquivos_criados += 1
        agendar_pdf(novo_caminho, novo_idx_mes, novo_ano)

    # Gera/atualiza os PDFs em pasta temporária e distribui nas pastas de cada mês/ano
    lista_planilhas = [arq for arq, _, _ in itens_para_pdf]
    metodo_usado = "Nenhum PDF precisou ser gerado"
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
        "arquivos_atualizados": arquivos_atualizados,
        "pdfs_movidos": pdfs_movidos,
        "metodo_usado": metodo_usado,
    }

if __name__ == "__main__":
    from interface import iniciar_interface
    iniciar_interface()
