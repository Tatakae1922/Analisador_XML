# -*- coding: utf-8 -*-
"""
====================================================================
 ANALISADOR DE NF-e  --  Programa Unico
 HEC ASSESSORIA CONTABIL S/S LTDA.
====================================================================
Le arquivos XML de NF-e, NFC-e (Cupom Fiscal), CT-e e NFS-e Nacional
dentro de uma ou mais pastas (varre subpastas tambem, inclusive XMLs
dentro de arquivos .zip, sem precisar extrair manualmente), identifica
automaticamente qual desses tipos cada um e (a NFC-e e diferenciada da
NF-e pela tag <mod>65</mod>), e extrai os campos principais para uma
planilha Excel (.xlsx) ou CSV -- cada tipo de documento numa aba
separada -- ja formatada com as cores da HEC.

Campos extraidos da NF-e (a NFC-e/Cupom Fiscal usa os mesmos campos,
so vai para a aba "NFC-e (Cupom Fiscal)" em vez de "NFe"):
    - chNFe   -> Chave de Acesso (44 digitos)
    - nNF     -> Numero da Nota
    - dhEmi   -> Data de Emissao (formatada dd/mm/aaaa + ISO original)
    - CNPJ    -> CNPJ do Emitente
    - xNome   -> Nome/Razao Social do Emitente
    - vNF     -> Valor Total da Nota Fiscal
    - CFOP    -> CFOP(s) dos itens da nota (um ou mais, separados por " / ")
    - dest/xNome -> Nome do Comprador/Destinatario
    - dest/CNPJ, dest/CPF ou dest/idEstrangeiro -> documento do
                    Comprador/Destinatario (idEstrangeiro nas exportacoes)
    - infCpl  -> Informacoes Complementares (observacoes da nota)
    - infAdFisco -> Informacoes Adicionais de Interesse do Fisco (o
                    DANFE mostra junto com o infCpl, na mesma caixa de
                    "Dados Adicionais" -- e onde ficam, por exemplo, as
                    fundamentacoes legais das notas de exportacao)
    - cobr/fat/nFat -> Numero da Fatura/Duplicata (quando a nota tem)
    - cobr/dup      -> Parcelas (numero, vencimento e valor) -- vao para
                       uma aba separada "Fatura e Duplicatas", uma linha
                       por parcela, só das notas que tem esse campo
    - infCpl (texto) -> orcamento, sinal, saldo, a vista -- extracao
                       heuristica, aba separada "Condicoes de Pagamento"

Campos extraidos do CT-e (aba "CT-e"): chave de acesso, numero, data
de emissao, CFOP, transportadora/remetente/destinatario, municipios e
UF de inicio/fim, valor total da prestacao, valor a receber,
vencimento(s) e observacoes.

Campos extraidos da NFS-e Nacional (aba "NFS-e"): numero, data,
competencia, local de emissao, prestador, tomador, descricao do
servico, base de calculo/aliquota/valor do ISS, valor liquido e
informacoes complementares.

INSTALACAO (se for rodar o .py direto, sem o executavel)
----------------------------------------------------------
    pip install pandas openpyxl customtkinter pillow
====================================================================
"""

import os
import re
import sys
import threading
import xml.etree.ElementTree as ET
import zipfile

import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import customtkinter as ctk
from tkinter import filedialog, messagebox
import tkinter as tk

# Motor de retencoes em NFS-e (arquivo motor_retencoes.py, ao lado
# deste). E ele que le NFS-e em PDF (layout antigo de prefeitura,
# DANFSe nacional e PDF escaneado via OCR) e que sabe separar o que e
# RETENCAO de verdade do que e tributo da propria operacao.
# Se o pdfplumber nao estiver instalado, o programa continua
# funcionando normalmente, so sem a parte de PDF/retencoes.
try:
    import motor_retencoes
    MOTOR_RETENCOES_OK = True
except ImportError:
    MOTOR_RETENCOES_OK = False

try:
    from PIL import Image
    PIL_OK = True
except ImportError:
    PIL_OK = False


def _caminho_recurso(nome_arquivo: str) -> str:
    """Resolve o caminho de um arquivo (ex.: logo.png) tanto rodando o
    .py direto quanto empacotado pelo PyInstaller (onedir/onefile)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, nome_arquivo)


# ====================================================================
# IDENTIDADE VISUAL -- mesma paleta usada nos demais programas HEC
# (Integrador de Extratos, Analisador de Tributos, Analisador de
# Retencoes, Conciliador), extraida da logo: globo verde-azulado. As
# cores de MARCA (verde/cinza) sao fixas nos dois temas -- so
# fundo/texto/borda mudam entre claro/escuro. A troca de tema
# acontece AO VIVO, sem reiniciar (ver App._aplicar_tema_ao_vivo).
# ====================================================================
VERDE_HEC = "#00926E"
VERDE_ESCURO = "#00674E"
VERDE_CLARO = "#E3F3EE"
CINZA_HEC = "#9A9A9C"
CINZA_ESCURO = "#5A5A5C"
COR_ERRO = "#C00000"
COR_ALERTA = "#E08A00"

_PALETA_ESCURA = {
    "COR_FUNDO": "#101214",
    "COR_FUNDO_MENU": "#181B1E",
    "COR_CARD": "#1C1F22",
    "COR_CARD_ATIVO": "#153029",
    "COR_BORDA": "#2B2F33",
    "COR_TEXTO": "#FFFFFF",
    "COR_MUTED": "#9AA0A6",
}
_PALETA_CLARA = {
    "COR_FUNDO": "#F4F5F6",
    "COR_FUNDO_MENU": "#E9EBED",
    "COR_CARD": "#FFFFFF",
    "COR_CARD_ATIVO": VERDE_CLARO,
    "COR_BORDA": "#D3D7DA",
    "COR_TEXTO": "#181A1B",
    "COR_MUTED": "#54585C",
}

FONTE = "Calibri"
NOME_ESCRITORIO = "HEC ASSESSORIA CONTABIL S/S LTDA."
VERSAO_PROGRAMA = "v03.0"  # atualize a cada nova versao gerada


def _caminho_preferencia_tema():
    """Fica ao lado do .exe (ou do .py) -- sobrevive a atualizacoes de
    versao porque nao fica dentro da pasta que o PyInstaller recria."""
    base = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "tema_preferido.txt")


def carregar_tema_preferido():
    try:
        with open(_caminho_preferencia_tema(), "r", encoding="utf-8-sig") as arquivo:
            return "claro" if arquivo.read().strip().lower() == "claro" else "escuro"
    except Exception:
        return "escuro"


def salvar_tema_preferido(tema):
    try:
        with open(_caminho_preferencia_tema(), "w", encoding="utf-8") as arquivo:
            arquivo.write(tema)
    except Exception:
        pass


TEMA_ATUAL = carregar_tema_preferido()
_paleta = _PALETA_CLARA if TEMA_ATUAL == "claro" else _PALETA_ESCURA

COR_FUNDO = _paleta["COR_FUNDO"]
COR_FUNDO_MENU = _paleta["COR_FUNDO_MENU"]
COR_CARD = _paleta["COR_CARD"]
COR_CARD_ATIVO = _paleta["COR_CARD_ATIVO"]
COR_BORDA = _paleta["COR_BORDA"]
COR_TEXTO = _paleta["COR_TEXTO"]
COR_MUTED = _paleta["COR_MUTED"]


# ------------------------------------------------------------------
# NAMESPACE DA NF-e
# ------------------------------------------------------------------
# Todo XML de NF-e usa esse "xmlns" (namespace). Sem informar isso
# para o ElementTree, as buscas por tag (ex: "nNF") nao encontram
# nada, porque internamente a tag "real" e algo como
# "{http://www.portalfiscal.inf.br/nfe}nNF".
NS = {"nfe": "http://www.portalfiscal.inf.br/nfe"}

# Os outros dois tipos de documento que o programa tambem reconhece --
# CT-e (Conhecimento de Transporte Eletronico) e NFS-e Nacional (Nota
# Fiscal de Servico padrao nacional) -- cada um com o seu proprio
# namespace XML, igual a NF-e.
NS_CTE = {"cte": "http://www.portalfiscal.inf.br/cte"}
NS_NFSE = {"nfse": "http://www.sped.fazenda.gov.br/nfse"}

# NFS-e MUNICIPAL no padrao ABRASF -- layout usado pelas prefeituras que
# ainda tem sistema proprio de nota de servico (inclusive a Nota Fiscal
# Paulistana, de Sao Paulo), diferente da NFS-e Nacional acima. O mesmo
# namespace serve para varias cidades; o municipio vem dentro do XML.
NS_ABRASF = {"a": "http://www.abrasf.org.br/nfse.xsd"}

# Codigo IBGE de Sao Paulo -- usado para identificar a Nota Fiscal
# Paulistana dentro das NFS-e ABRASF.
CODIGO_MUNICIPIO_SAO_PAULO = "3550308"


def extrair_texto(elemento, caminho, namespaces=NS):
    """
    Funcao auxiliar para buscar um campo dentro do XML e devolver o
    texto dele, ja tratando os casos em que o campo nao existe.

    Se o campo nao for encontrado, devolve uma string vazia "" em
    vez de quebrar o script - isso e importante porque nem toda
    nota tem, por exemplo, informacoes complementares (infCpl).
    """
    encontrado = elemento.find(caminho, namespaces)
    if encontrado is not None and encontrado.text is not None:
        return encontrado.text.strip()
    return ""


def extrair_chave_acesso(root):
    """
    A chave de acesso (44 digitos) pode aparecer em dois lugares,
    dependendo de como o XML foi baixado/salvo:

    1) Dentro de <protNFe><infProt><chNFe> - quando o arquivo e o
       "XML completo" (nfeProc), que inclui o protocolo de
       autorizacao da SEFAZ.

    2) Caso o arquivo seja "so a NFe" (sem o protocolo), a chave fica
       embutida no atributo "Id" da tag <infNFe>, no formato "NFe" +
       44 digitos. Nesse caso, extraimos a chave removendo o prefixo
       "NFe".
    """
    chave = extrair_texto(root, ".//nfe:protNFe/nfe:infProt/nfe:chNFe")
    if chave:
        return chave

    inf_nfe = root.find(".//nfe:infNFe", NS)
    if inf_nfe is not None:
        id_attr = inf_nfe.get("Id", "")  # ex: "NFe3526060161..."
        if id_attr.startswith("NFe"):
            return id_attr[3:]
        return id_attr

    return ""


def extrair_data_emissao_formatada(data_emissao_iso):
    """
    Recebe a data/hora de emissao no formato ISO da NF-e
    (ex: "2026-08-14T10:30:00-03:00") e devolve apenas a data no
    formato brasileiro "dd/mm/aaaa". Se o formato vier diferente do
    esperado (ou vazio), devolve o valor original sem alteracoes.
    """
    if not data_emissao_iso:
        return ""
    try:
        ano, mes, dia = data_emissao_iso[:10].split("-")
        return f"{dia}/{mes}/{ano}"
    except (ValueError, IndexError):
        return data_emissao_iso


def extrair_cfops(inf_nfe):
    """
    Uma nota fiscal pode ter varios itens (tag <det>), e cada item
    tem o seu proprio CFOP dentro de <det><prod><CFOP>. Essa funcao
    coleta todos os CFOPs encontrados, remove repetidos (mantendo a
    ordem) e devolve como uma unica string, separada por " / " quando
    houver mais de um.
    """
    cfops_encontrados = []
    for cfop_elemento in inf_nfe.findall(".//nfe:det/nfe:prod/nfe:CFOP", NS):
        if cfop_elemento.text:
            cfop = cfop_elemento.text.strip()
            if cfop and cfop not in cfops_encontrados:
                cfops_encontrados.append(cfop)
    return " / ".join(cfops_encontrados)


def extrair_descricao_produtos(inf_nfe):
    """
    Cada item da nota (tag <det>) tem a descricao do produto/servico
    em <det><prod><xProd>. Essa funcao junta a descricao de TODOS os
    itens numa unica string, separadas por " / " -- assim a planilha
    mostra, numa coluna so, tudo o que foi vendido naquela nota.

    Diferente do CFOP (ver extrair_cfops), aqui as repeticoes NAO sao
    removidas: se a nota tem o mesmo produto em dois itens diferentes
    (ex.: mesma bebida em dois lancamentos), os dois aparecem, porque
    representam linhas reais da nota.
    """
    descricoes = []
    for produto in inf_nfe.findall(".//nfe:det/nfe:prod/nfe:xProd", NS):
        if produto.text and produto.text.strip():
            descricoes.append(produto.text.strip())
    return " / ".join(descricoes)


def extrair_itens_nfe(inf_nfe, nome_arquivo, chave_acesso, numero_nota):
    """
    Devolve uma lista de dicts, UMA LINHA POR ITEM da nota (cada tag
    <det>), com codigo, descricao, NCM, CFOP, unidade, quantidade e
    valores do item. Alimenta a aba "Itens da Nota" da planilha.

    Ter uma linha por item (em vez de tudo espremido numa celula so)
    e o que permite, no Excel, filtrar por produto, somar por NCM ou
    por CFOP e conferir item a item -- mesma ideia da aba "Fatura e
    Duplicatas", que tem uma linha por parcela.
    """
    linhas_itens = []
    for indice, det in enumerate(inf_nfe.findall("nfe:det", NS), start=1):
        # O numero do item vem no atributo nItem de <det>; se vier
        # vazio (nota fora do padrao), cai na contagem sequencial.
        numero_item = det.get("nItem") or str(indice)
        linhas_itens.append({
            "Arquivo de Origem": nome_arquivo,
            "Chave de Acesso (chNFe)": chave_acesso,
            "Numero da Nota (nNF)": numero_nota,
            "Item": numero_item,
            "Codigo do Produto (cProd)": extrair_texto(det, "nfe:prod/nfe:cProd"),
            "Descricao (xProd)": extrair_texto(det, "nfe:prod/nfe:xProd"),
            "NCM": extrair_texto(det, "nfe:prod/nfe:NCM"),
            "CFOP": extrair_texto(det, "nfe:prod/nfe:CFOP"),
            "Unidade (uCom)": extrair_texto(det, "nfe:prod/nfe:uCom"),
            "Quantidade (qCom)": extrair_texto(det, "nfe:prod/nfe:qCom"),
            "Valor Unitario (vUnCom)": extrair_texto(det, "nfe:prod/nfe:vUnCom"),
            "Valor Total do Item (vProd)": extrair_texto(det, "nfe:prod/nfe:vProd"),
        })
    return linhas_itens


def extrair_cnpj_cpf_destinatario(inf_nfe):
    """
    O destinatario (comprador) pode ser identificado por CNPJ (pessoa
    juridica), CPF (pessoa fisica) ou, nas EXPORTACOES (CFOP 7xxx),
    por idEstrangeiro -- que e o documento do comprador no exterior. A
    NF-e preenche so um dos tres. Essa funcao tenta nessa ordem.

    Obs.: em exportacao o idEstrangeiro pode vir vazio no XML (o
    emissor nao e obrigado a informar), e nesse caso a coluna fica em
    branco mesmo -- o comprador so aparece pelo nome (dest/xNome).
    """
    for caminho in ("nfe:dest/nfe:CNPJ", "nfe:dest/nfe:CPF", "nfe:dest/nfe:idEstrangeiro"):
        valor = extrair_texto(inf_nfe, caminho)
        if valor:
            return valor
    return ""


def extrair_fatura_e_duplicatas(inf_nfe):
    """
    O bloco <cobr> (cobranca) e OPCIONAL na NF-e -- só aparece quando a
    venda foi feita a prazo/faturada. Quando existe, traz:

        <fat>  -> os dados da FATURA/DUPLICATA como um todo (numero)
        <dup>  -> uma ou mais parcelas, cada uma com numero (nDup),
                  data de vencimento (dVenc) e valor (vDup)

    Devolve uma tupla (numero_fatura, lista_parcelas):
        numero_fatura  -> string (nFat), ou "" se a nota nao tem cobr/fat
        lista_parcelas -> lista de dicts {"nDup", "dVenc", "vDup"},
                           vazia se a nota nao tem nenhuma parcela
    """
    numero_fatura = extrair_texto(inf_nfe, "nfe:cobr/nfe:fat/nfe:nFat")

    lista_parcelas = []
    for dup_elemento in inf_nfe.findall("nfe:cobr/nfe:dup", NS):
        lista_parcelas.append({
            "nDup": extrair_texto(dup_elemento, "nfe:nDup"),
            "dVenc": extrair_texto(dup_elemento, "nfe:dVenc"),
            "vDup": extrair_texto(dup_elemento, "nfe:vDup"),
        })

    return numero_fatura, lista_parcelas


def _texto_valor_br_para_float(texto_valor):
    """Converte um valor no formato BR ("25.000,00") para float. Devolve
    None se o texto nao for um numero valido."""
    texto_limpo = texto_valor.replace(".", "").replace(",", ".")
    try:
        return float(texto_limpo)
    except ValueError:
        return None


# Formato de valor monetario BR dentro de texto livre: grupos de 3
# digitos separados por ponto (milhar, opcional) + virgula + 2 casas
# decimais -- ex.: "25.000,00" ou "199,90". Usar so "[\d.,]+" (sem essa
# exigencia de 2 casas decimais no final) pega de brinde a pontuacao
# da FRASE (ex.: a virgula de "R$25.000,00, pago via..."), quebrando a
# conversao para numero.
PADRAO_VALOR_BR = r"(\d{1,3}(?:\.\d{3})*,\d{2})"


def extrair_condicoes_pagamento_do_texto(texto_infcpl, valor_total_nota=None):
    """
    A NF-e NAO tem um campo estruturado para "sinal/entrada",
    "orcamento", "a vista" ou "condicao de pagamento por extenso" --
    quando o emissor descreve isso, e sempre como TEXTO LIVRE dentro
    de infCpl (Informacoes Complementares / Dados Adicionais). Por
    ser texto livre, cada empresa/ERP escreve de um jeito diferente --
    esta funcao e uma extracao HEURISTICA (por padroes de texto,
    regex) que funciona para redacoes parecidas com o exemplo:

        "VENDA EFETUADA CONFORME ORCAMENTO 573/2025G. FORMA DE
        PAGAMENTO: SINAL NO VALOR DE R$25.000,00, PAGO VIA
        PIX/TRANSF E SALDO NO VALOR DE R$10.225,56 EM 02 BOLETOS
        BANCARIOS COM VENCIMENTO 30/60 DIAS APOS DATA DE EMISSAO..."

    ou, para venda a vista:

        "PAGAMENTO A VISTA" / "VENDA A VISTA NO VALOR DE R$1.500,00"

    Quando o texto tiver uma redacao muito diferente, os campos que
    nao forem reconhecidos ficam de fora do dicionario devolvido (nao
    "adivinha" nem inventa valor) -- EXCECAO: quando a palavra "A
    VISTA" aparece mas nenhum valor e informado junto, assume-se o
    Valor Total da Nota (vNF) como o valor a vista, ja que e o unico
    valor que faz sentido nesse caso. Por isso o texto original tambem
    e mantido na planilha, para conferencia manual de qualquer nota.

    'valor_total_nota' -> float com o vNF da nota (ou None), usado
    apenas como fallback do "Valor a Vista" quando o texto nao traz
    um valor explicito.

    Devolve um dicionario (vazio se nada foi reconhecido) com as
    chaves que forem encontradas dentre:
        "Numero do Orcamento", "Valor do Sinal/Entrada",
        "Valor Residual/Saldo", "Quantidade de Parcelas (texto)",
        "Vencimento/Prazo (texto)", "Valor a Vista"
    """
    if not texto_infcpl:
        return {}

    texto = texto_infcpl.upper()
    resultado = {}

    combinacao = re.search(r"OR[CÇ]AMENTO\s*N?[ºO°:]*\s*([A-Z0-9./-]+)", texto)
    if combinacao:
        resultado["Numero do Orcamento"] = combinacao.group(1).rstrip(".,")

    combinacao = re.search(r"SINAL(?:\s+NO\s+VALOR\s+DE)?\s*R\$\s*" + PADRAO_VALOR_BR, texto)
    if combinacao:
        resultado["Valor do Sinal/Entrada"] = _texto_valor_br_para_float(combinacao.group(1))

    combinacao = re.search(r"(?:SALDO|VALOR\s+RESIDUAL)(?:\s+NO\s+VALOR\s+DE)?\s*R\$\s*" + PADRAO_VALOR_BR, texto)
    if combinacao:
        resultado["Valor Residual/Saldo"] = _texto_valor_br_para_float(combinacao.group(1))

    combinacao = re.search(r"(\d+)\s*BOLET", texto) or re.search(r"EM\s+(\d+)\s*(?:PARCELAS|VEZES)", texto)
    if combinacao:
        resultado["Quantidade de Parcelas (texto)"] = int(combinacao.group(1))

    combinacao = re.search(r"VENCIMENTO\S*\s+(.+?)(?:\.|$)", texto)
    if combinacao:
        resultado["Vencimento/Prazo (texto)"] = combinacao.group(1).strip().rstrip(".")

    # "A VISTA" ("A" ou "À") -- procura um valor logo depois da
    # expressao (ex.: "A VISTA NO VALOR DE R$1.500,00"); se a palavra
    # aparecer mas sem valor nenhum junto, cai no valor total da nota.
    if re.search(r"[AÀ]\s*VISTA", texto):
        combinacao = re.search(r"[AÀ]\s*VISTA(?:\s+NO\s+VALOR\s+DE)?\s*R\$\s*" + PADRAO_VALOR_BR, texto)
        if combinacao:
            resultado["Valor a Vista"] = _texto_valor_br_para_float(combinacao.group(1))
        else:
            resultado["Valor a Vista"] = valor_total_nota

    return resultado


def _caminho_longo_windows(caminho):
    """
    O Windows, por padrao, nao abre arquivos cujo caminho completo passe
    de 260 caracteres -- e as pastas de XML dos clientes chegam nisso
    facil (ex.: ...\\RelatorioMensal-2026-05_CNPJ_...\\CTe\\CTE\\NF 85884 -
    BRINKS SEGURANCA E TRANSPORTES ... .xml tem 261). O prefixo "\\\\?\\"
    (ou "\\\\?\\UNC\\" para pastas de rede \\\\servidor\\...) desliga esse
    limite. Fora do Windows, devolve o caminho sem mudanca.
    """
    if os.name != "nt":
        return caminho
    caminho_absoluto = os.path.abspath(caminho)
    if caminho_absoluto.startswith("\\\\?\\"):
        return caminho_absoluto
    if caminho_absoluto.startswith("\\\\"):
        return "\\\\?\\UNC\\" + caminho_absoluto[2:]
    return "\\\\?\\" + caminho_absoluto


def _ler_xml_da_fonte(fonte, callback_log):
    """
    Le o XML de uma 'fonte' (ver listar_fontes_xml) e devolve uma
    tupla (root, nome_arquivo):

        root         -> a raiz (Element) do XML ja parseado, ou None
                         se nao foi possivel ler (erro ja avisado via
                         callback_log)
        nome_arquivo -> nome para exibicao/planilha (ex.: "3016.xml",
                         ou "3016.xml (dentro de notas.zip)")

    'fonte' aceita dois formatos:
        - uma string: caminho de um arquivo .xml solto no disco
        - uma tupla ("zip", caminho_do_zip, nome_interno): um .xml que
          esta DENTRO de um arquivo .zip, sem precisar extrair primeiro

    Erro de leitura (XML corrompido, arquivo sumiu, sem permissao etc.)
    vira so um aviso no log -- nunca derruba o processamento do lote.
    """
    if isinstance(fonte, tuple):
        _tipo, caminho_zip, nome_interno = fonte
        nome_exibicao = f"{nome_interno} (dentro de {os.path.basename(caminho_zip)})"
        try:
            with zipfile.ZipFile(_caminho_longo_windows(caminho_zip)) as arquivo_zip:
                conteudo = arquivo_zip.read(nome_interno)
            root = ET.fromstring(conteudo)
        except (ET.ParseError, zipfile.BadZipFile, KeyError, OSError) as erro:
            callback_log(f"[AVISO] Nao foi possivel ler o XML '{nome_exibicao}': {erro}")
            return None, nome_exibicao
        return root, nome_exibicao

    try:
        arvore = ET.parse(_caminho_longo_windows(fonte))
        root = arvore.getroot()
    except (ET.ParseError, OSError) as erro:
        callback_log(f"[AVISO] Nao foi possivel ler o XML '{os.path.basename(fonte)}': {erro}")
        return None, os.path.basename(fonte)
    return root, os.path.basename(fonte)


def identificar_tipo_documento(root):
    """
    Identifica qual dos tipos de documento reconhecidos pelo programa
    o XML representa, procurando a tag "principal" de cada um em
    qualquer lugar da arvore (funciona tanto para o XML "puro" quanto
    para a versao com o protocolo de autorizacao anexado, ex.:
    nfeProc/cteProc). Devolve "nfe", "nfce", "cte", "nfse", ou None se
    nao for nenhum desses.

    NF-e e NFC-e (Nota Fiscal de Consumidor Eletronica -- o "cupom
    fiscal" eletronico que substituiu o antigo cupom do ECF) usam
    exatamente o mesmo layout/namespace de XML -- a UNICA diferenca
    entre os dois e a tag <ide><mod>: "55" e NF-e (venda para outra
    empresa), "65" e NFC-e (venda direta ao consumidor final, o
    "cupom"). Por isso, sem checar o <mod>, os dois ficariam
    misturados na mesma aba.
    """
    inf_nfe = root.find(".//nfe:infNFe", NS)
    if inf_nfe is not None:
        modelo = extrair_texto(inf_nfe, "nfe:ide/nfe:mod")
        return "nfce" if modelo == "65" else "nfe"
    if root.find(".//cte:infCte", NS_CTE) is not None:
        return "cte"
    if root.find(".//nfse:infNFSe", NS_NFSE) is not None:
        return "nfse"
    if root.find(".//a:InfNfse", NS_ABRASF) is not None:
        return "nfse_abrasf"
    # Cancelamento de NFS-e nao vem dentro da nota: e um arquivo
    # <evento> separado, que aponta a chave da nota cancelada.
    if root.find(".//nfse:chNFSe", NS_NFSE) is not None:
        return "evento_cancelamento"
    return None


def extrair_retencoes_nfe(inf_nfe):
    """
    Le o grupo <retTrib> do total da NF-e -- as retencoes na fonte que o
    emitente declara na propria nota (PIS, COFINS, CSLL, IRRF e
    contribuicao previdenciaria/INSS), mais o ISS quando a NF-e tem
    servico (grupo ISSQNtot). Base: MOC da NF-e, grupo W23.

    Observacao importante: numa NF-e de MERCADORIA essas tags
    normalmente nao existem -- retencao de PIS/COFINS/CSLL/IRRF e
    propria de SERVICO. Por isso todas as colunas ficam vazias quando o
    grupo nao vem na nota, em vez de mostrar 0,00.
    """
    def txt(caminho):
        return extrair_texto(inf_nfe, caminho, NS)

    pis = _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vRetPIS"))
    cofins = _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vRetCOFINS"))
    csll = _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vRetCSLL"))
    irrf = _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vIRRF"))
    inss = _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vRetPrev"))
    # ISS retido na NF-e de servico: o campo do item (vISSRetencao) e a
    # informacao confiavel; o ISSQNtot/vISS e o ISS devido (nao retido).
    iss = _float_ou_zero(extrair_texto(inf_nfe, ".//nfe:ISSQN/nfe:vISSRetencao", NS))

    total = round(pis + cofins + csll + irrf + inss + iss, 2)
    aviso_csrf = detectar_csrf_agregada(
        _float_ou_zero(txt("nfe:total/nfe:ICMSTot/nfe:vNF")), pis, cofins, csll)
    nomes = [n for n, v in (("ISS", iss), ("PIS", pis), ("COFINS", cofins),
                            ("CSLL", csll), ("IRRF", irrf), ("INSS", inss)) if v]
    if {"PIS", "COFINS", "CSLL"} <= set(nomes):
        nomes.append("(CSRF 4,65% = PIS+COFINS+CSLL)")

    return {
        "ISS Retido (vISSRetencao)": _valor_ou_vazio(iss),
        "PIS Retido (vRetPIS)": _valor_ou_vazio(pis),
        "COFINS Retido (vRetCOFINS)": _valor_ou_vazio(cofins),
        "CSLL Retido (vRetCSLL)": _valor_ou_vazio(csll),
        "IRRF Retido (vIRRF)": _valor_ou_vazio(irrf),
        "INSS Retido (vRetPrev)": _valor_ou_vazio(inss),
        "Base de Calculo do IRRF (vBCIRRF)": _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vBCIRRF")) or "",
        "Base de Calculo do INSS (vBCRetPrev)": _float_ou_zero(txt("nfe:total/nfe:retTrib/nfe:vBCRetPrev")) or "",
        "Total Retido": _valor_ou_vazio(total),
        "Tributos Retidos": " + ".join(nomes),
        "_iss": iss, "_pis": pis, "_cofins": cofins,
        "_csll": csll, "_irrf": irrf, "_inss": inss,
        "_total_retido": total, "_csrf_agregada": bool(aviso_csrf),
        "Alerta de Retencao": aviso_csrf,
    }


# ----------------------------------------------------------------------
# REFORMA TRIBUTARIA -- CRONOGRAMA E LEITURA DO GRUPO IBSCBS DA NF-e
# ----------------------------------------------------------------------
# A NF-e ganhou o grupo IBSCBS pela NT 2025.002 (por item, em
# det/imposto/IBSCBS, e totalizado em total/IBSCBSTot). As notas de
# 2026 dos clientes JA vem com esse grupo preenchido.

def observacao_fase_reforma(data_emissao_iso):
    """
    Explica, na propria linha da planilha, o que o IBS/CBS daquela nota
    significa no ano em que ela foi emitida -- a diferenca entre o que
    e teste e o que vira imposto exigido muda completamente a leitura
    do numero.
    """
    ano = ""
    for texto in (data_emissao_iso or "",):
        if len(texto) >= 4 and texto[:4].isdigit():
            ano = texto[:4]
        elif len(texto) >= 10 and texto[6:10].isdigit():
            ano = texto[6:10]
    if not ano:
        return ""
    ano = int(ano)
    if ano <= 2025:
        return "Antes da vigencia do IBS/CBS."
    if ano == 2026:
        return ("2026 - FASE DE TESTE (EC 132/2023; LC 214/2025): IBS 0,1% e CBS 0,9% "
                "sao informativos, compensaveis com PIS/COFINS, e NAO somam ao total "
                "da nota. Em 2026 o IBS/CBS tambem NAO integra a base do ICMS "
                "(SEFAZ/SP, RC 32.303/2025 e 33.083/2026).")
    if ano == 2027:
        return ("2027 - CBS EXIGIDA integralmente (PIS/COFINS extintos) e inicio do "
                "Imposto Seletivo; IBS continua em 0,1%. A partir de 2027 o IBS/CBS "
                "passa a integrar a base do ICMS (SEFAZ/SP, RC 32.931/2025 e "
                "40.123/2026), ressalvada decisao judicial.")
    if ano == 2028:
        return "2028 - CBS integral e IBS ainda em 0,1% (ultimo ano da aliquota de transicao)."
    if 2029 <= ano <= 2032:
        return (f"{ano} - transicao: IBS em elevacao gradual e ICMS/ISS em reducao "
                "proporcional (EC 132/2023, art. 128).")
    return "2033 em diante - IBS e CBS integrais; ICMS, ISS, PIS e COFINS extintos."


def extrair_reforma_tributaria_nfe(inf_nfe):
    """
    Le o grupo IBSCBS da NF-e/NFC-e: os totais em total/IBSCBSTot e,
    do primeiro item, o CST e a classificacao tributaria (cClassTrib).
    Devolve None quando a nota nao tem o grupo (notas anteriores a
    NT 2025.002).
    """
    total_rtc = inf_nfe.find("nfe:total/nfe:IBSCBSTot", NS)
    item_rtc = inf_nfe.find(".//nfe:imposto/nfe:IBSCBS", NS)
    if total_rtc is None and item_rtc is None:
        return None

    def t(caminho):
        return extrair_texto(total_rtc, caminho, NS) if total_rtc is not None else ""

    def i(caminho):
        return extrair_texto(item_rtc, caminho, NS) if item_rtc is not None else ""

    valor_ibs_uf = _float_ou_zero(t("nfe:gIBS/nfe:gIBSUF/nfe:vIBSUF"))
    valor_ibs_mun = _float_ou_zero(t("nfe:gIBS/nfe:gIBSMun/nfe:vIBSMun"))
    valor_ibs = _float_ou_zero(t("nfe:gIBS/nfe:vIBS"))
    valor_cbs = _float_ou_zero(t("nfe:gCBS/nfe:vCBS"))
    valor_is = _float_ou_zero(extrair_texto(inf_nfe, "nfe:total/nfe:ISTot/nfe:vIS", NS))
    credito_ibs = _float_ou_zero(t("nfe:gIBS/nfe:vCredPres"))
    credito_cbs = _float_ou_zero(t("nfe:gCBS/nfe:vCredPres"))
    diferido = round(_float_ou_zero(t("nfe:gIBS/nfe:gIBSUF/nfe:vDif"))
                     + _float_ou_zero(t("nfe:gIBS/nfe:gIBSMun/nfe:vDif"))
                     + _float_ou_zero(t("nfe:gCBS/nfe:vDif")), 2)
    devolucao = round(_float_ou_zero(t("nfe:gIBS/nfe:gIBSUF/nfe:vDevTrib"))
                      + _float_ou_zero(t("nfe:gIBS/nfe:gIBSMun/nfe:vDevTrib"))
                      + _float_ou_zero(t("nfe:gCBS/nfe:vDevTrib")), 2)

    # Checagem do art. 13, par. 1, II, "a" da LC 87/1996 ("calculo por
    # dentro" do ICMS). Em 2026 o IBS/CBS NAO integra a base do ICMS
    # (SEFAZ/SP, RC 32.303/2025 e 33.083/2026); de 2027 em diante passa a
    # integrar (RC 32.931/2025 e 40.123/2026), ressalvada decisao
    # judicial. A conferencia aqui e apenas indiciaria: as duas bases
    # podem divergir por motivos legitimos (reducao de base, frete,
    # itens fora do ICMS), por isso o texto da coluna nunca afirma
    # irregularidade -- so aponta a nota para conferencia manual.
    base_icms = _float_ou_zero(extrair_texto(inf_nfe, "nfe:total/nfe:ICMSTot/nfe:vBC", NS))
    base_rtc = _float_ou_zero(t("nfe:vBCIBSCBS"))
    if not (valor_ibs + valor_cbs) or not base_icms:
        situacao_base_icms = ""
    elif abs(base_icms - (base_rtc + valor_ibs + valor_cbs)) <= 0.02:
        situacao_base_icms = ("Indicio de que o IBS/CBS ENTROU na base do ICMS -- "
                              "conferir (indevido ate 2026, devido de 2027 em diante)")
    else:
        situacao_base_icms = "Sem indicio de IBS/CBS na base do ICMS"

    return {
        "CST IBS/CBS": i("nfe:CST"),
        "Classificacao Tributaria (cClassTrib)": i("nfe:cClassTrib"),
        "Indicador de Operacao (cIndOp)": "",
        "Base de Calculo IBS/CBS": _float_ou_zero(t("nfe:vBCIBSCBS")) or "",
        "Aliquota IBS Estadual %": i("nfe:gIBSCBS/nfe:gIBSUF/nfe:pIBSUF"),
        "Valor IBS Estadual": _valor_ou_vazio(valor_ibs_uf),
        "Aliquota IBS Municipal %": i("nfe:gIBSCBS/nfe:gIBSMun/nfe:pIBSMun"),
        "Valor IBS Municipal": _valor_ou_vazio(valor_ibs_mun),
        "Valor IBS Total": _valor_ou_vazio(valor_ibs),
        "Aliquota CBS %": i("nfe:gIBSCBS/nfe:gCBS/nfe:pCBS"),
        "Valor CBS": _valor_ou_vazio(valor_cbs),
        "Imposto Seletivo (vIS)": _valor_ou_vazio(valor_is),
        "Total IBS + CBS + IS": _valor_ou_vazio(round(valor_ibs + valor_cbs + valor_is, 2)),
        "Credito Presumido IBS": _valor_ou_vazio(credito_ibs),
        "Credito Presumido CBS": _valor_ou_vazio(credito_cbs),
        "IBS/CBS Diferido (vDif)": _valor_ou_vazio(diferido),
        "Devolucao de Tributo (vDevTrib)": _valor_ou_vazio(devolucao),
        "Base de Calculo do ICMS (vBC)": _valor_ou_vazio(base_icms),
        "IBS/CBS na base do ICMS (LC 87/96, art. 13)": situacao_base_icms,
        "_total_rtc": round(valor_ibs + valor_cbs + valor_is, 2),
    }


def _processar_nfe(root, nome_arquivo):
    """
    Extrai os campos de uma NF-e ja identificada. Devolve uma tupla
    (dados, linhas_parcelas, linha_condicao_pagamento, linhas_itens) --
    ver processar_arquivo_xml. 'dados' vem None se a tag infNFe nao for
    encontrada (nao deveria acontecer, ja que identificar_tipo_documento
    ja confirmou -- e so uma segunda checagem defensiva).
    """
    inf_nfe = root.find(".//nfe:infNFe", NS)
    if inf_nfe is None:
        return None, [], None, []

    dhEmi = extrair_texto(inf_nfe, "nfe:ide/nfe:dhEmi")
    chave_acesso = extrair_chave_acesso(root)
    numero_nota = extrair_texto(inf_nfe, "nfe:ide/nfe:nNF")
    texto_infcpl = extrair_texto(inf_nfe, "nfe:infAdic/nfe:infCpl")
    # O bloco <infAdic> ("Dados Adicionais" do DANFE) tem DOIS campos de
    # texto, e o DANFE impresso mostra os dois na mesma caixa:
    #   infCpl      -> Informacoes Complementares (de interesse do contribuinte)
    #   infAdFisco  -> Informacoes Adicionais de Interesse do Fisco
    # Ler so o infCpl deixava de fora, por exemplo, a fundamentacao legal
    # das notas de exportacao (imunidade de IPI, nao incidencia de ICMS,
    # isencao de PIS/COFINS), que o emissor costuma por no infAdFisco.
    texto_inf_fisco = extrair_texto(inf_nfe, "nfe:infAdic/nfe:infAdFisco")
    texto_valor_total_nota = extrair_texto(inf_nfe, "nfe:total/nfe:ICMSTot/nfe:vNF")
    try:
        valor_total_nota = float(texto_valor_total_nota) if texto_valor_total_nota else None
    except ValueError:
        valor_total_nota = None

    numero_fatura, lista_parcelas = extrair_fatura_e_duplicatas(inf_nfe)

    retencoes = extrair_retencoes_nfe(inf_nfe)
    reforma = extrair_reforma_tributaria_nfe(inf_nfe)

    dados = {
        "Chave de Acesso (chNFe)": chave_acesso,
        "Numero da Nota (nNF)": numero_nota,
        "Data de Emissao": extrair_data_emissao_formatada(dhEmi),
        "Data/Hora de Emissao (dhEmi)": dhEmi,
        "CNPJ Emitente": extrair_texto(inf_nfe, "nfe:emit/nfe:CNPJ"),
        "Nome Emitente (xNome)": extrair_texto(inf_nfe, "nfe:emit/nfe:xNome"),
        "Nome do Comprador (dest/xNome)": extrair_texto(inf_nfe, "nfe:dest/nfe:xNome"),
        "CNPJ/CPF do Comprador": extrair_cnpj_cpf_destinatario(inf_nfe),
        # Nas exportacoes (CFOP 7xxx) o comprador fica no exterior --
        # essa coluna mostra o pais (nas vendas internas vem "BRASIL"
        # ou em branco).
        "Pais do Comprador": extrair_texto(inf_nfe, "nfe:dest/nfe:enderDest/nfe:xPais"),
        "Descricao dos Produtos": extrair_descricao_produtos(inf_nfe),
        "Valor Total da Nota (vNF)": texto_valor_total_nota,
        "CFOP": extrair_cfops(inf_nfe),
        # infCpl fica dentro de <infAdic>, por isso o caminho tem os dois niveis:
        "Informacoes Complementares (infCpl)": texto_infcpl,
        "Informacoes ao Fisco (infAdFisco)": texto_inf_fisco,
        "Numero da Fatura (nFat)": numero_fatura,
        "Quantidade de Parcelas": len(lista_parcelas),
        "Arquivo de Origem": nome_arquivo,
    }
    dados.pop("Arquivo de Origem")
    dados.update({k: v for k, v in retencoes.items() if not k.startswith("_")})
    dados["Tem IBS/CBS (Reforma)?"] = "Sim" if reforma else "Nao"
    dados["Total IBS + CBS + IS"] = _valor_ou_vazio(reforma["_total_rtc"]) if reforma else ""
    dados["Arquivo de Origem"] = nome_arquivo
    dados["_retencoes"] = retencoes
    dados["_reforma"] = reforma

    linhas_parcelas = []
    for indice, parcela in enumerate(lista_parcelas, start=1):
        linhas_parcelas.append({
            "Arquivo de Origem": nome_arquivo,
            "Chave de Acesso (chNFe)": chave_acesso,
            "Numero da Nota (nNF)": numero_nota,
            "Numero da Fatura (nFat)": numero_fatura,
            "Parcela": indice,
            "Numero da Parcela (nDup)": parcela["nDup"],
            "Vencimento": extrair_data_emissao_formatada(parcela["dVenc"]),
            "Valor da Parcela (vDup)": parcela["vDup"],
        })

    condicoes_encontradas = extrair_condicoes_pagamento_do_texto(texto_infcpl, valor_total_nota)
    linha_condicao_pagamento = None
    if condicoes_encontradas:
        linha_condicao_pagamento = {
            "Arquivo de Origem": nome_arquivo,
            "Chave de Acesso (chNFe)": chave_acesso,
            "Numero da Nota (nNF)": numero_nota,
            "Numero do Orcamento": condicoes_encontradas.get("Numero do Orcamento", ""),
            "Valor do Sinal/Entrada": condicoes_encontradas.get("Valor do Sinal/Entrada"),
            "Valor Residual/Saldo": condicoes_encontradas.get("Valor Residual/Saldo"),
            "Valor a Vista": condicoes_encontradas.get("Valor a Vista"),
            "Quantidade de Parcelas (texto)": condicoes_encontradas.get("Quantidade de Parcelas (texto)"),
            "Vencimento/Prazo (texto)": condicoes_encontradas.get("Vencimento/Prazo (texto)", ""),
            "Texto Original (infCpl)": texto_infcpl,
        }

    linhas_itens = extrair_itens_nfe(inf_nfe, nome_arquivo, chave_acesso, numero_nota)

    return dados, linhas_parcelas, linha_condicao_pagamento, linhas_itens


def _processar_cte(root, nome_arquivo):
    """
    Extrai os campos de um CT-e (Conhecimento de Transporte
    Eletronico) ja identificado. Devolve o dicionario de dados, ou
    None se a tag infCte nao for encontrada.
    """
    inf_cte = root.find(".//cte:infCte", NS_CTE)
    if inf_cte is None:
        return None

    def txt(caminho):
        return extrair_texto(inf_cte, caminho, NS_CTE)

    dhEmi = txt("cte:ide/cte:dhEmi")

    # A chave de acesso normalmente vem no protocolo de autorizacao
    # (protCTe/infProt/chCTe); se o arquivo nao tiver o protocolo,
    # cai para o atributo "Id" de <infCte> (formato "CTe" + 44 digitos),
    # igual se faz com a NF-e.
    chave_acesso = extrair_texto(root, ".//cte:protCTe/cte:infProt/cte:chCTe", NS_CTE)
    if not chave_acesso:
        id_attr = inf_cte.get("Id", "")
        chave_acesso = id_attr[3:] if id_attr.startswith("CTe") else id_attr

    # Vencimento(s) -- o bloco cobr/dup do CT-e tem a mesma estrutura
    # do da NF-e, mas normalmente e uma parcela unica (o frete e pago
    # de uma vez). Junta todas as datas encontradas, caso existam mais.
    vencimentos = [
        extrair_data_emissao_formatada(dup.findtext("cte:dVenc", default="", namespaces=NS_CTE))
        for dup in inf_cte.findall(".//cte:cobr/cte:dup", NS_CTE)
    ]
    vencimentos = [v for v in vencimentos if v]

    return {
        "Chave de Acesso (chCTe)": chave_acesso,
        "Numero do CT-e (nCT)": txt("cte:ide/cte:nCT"),
        "Data de Emissao": extrair_data_emissao_formatada(dhEmi),
        "Data/Hora de Emissao (dhEmi)": dhEmi,
        "CFOP": txt("cte:ide/cte:CFOP"),
        "CNPJ Transportadora (emit)": txt("cte:emit/cte:CNPJ"),
        "Nome Transportadora (emit/xNome)": txt("cte:emit/cte:xNome"),
        "CNPJ Remetente (rem)": txt("cte:rem/cte:CNPJ"),
        "Nome Remetente (rem/xNome)": txt("cte:rem/cte:xNome"),
        "CNPJ Destinatario (dest)": txt("cte:dest/cte:CNPJ"),
        "Nome Destinatario (dest/xNome)": txt("cte:dest/cte:xNome"),
        "Municipio de Inicio": txt("cte:ide/cte:xMunIni"),
        "UF de Inicio": txt("cte:ide/cte:UFIni"),
        "Municipio de Fim": txt("cte:ide/cte:xMunFim"),
        "UF de Fim": txt("cte:ide/cte:UFFim"),
        "Valor Total da Prestacao (vTPrest)": txt("cte:vPrest/cte:vTPrest"),
        "Valor a Receber (vRec)": txt("cte:vPrest/cte:vRec"),
        "Vencimento(s)": " / ".join(vencimentos),
        "Observacoes (xObs)": txt("cte:compl/cte:xObs"),
        "Arquivo de Origem": nome_arquivo,
    }


# ----------------------------------------------------------------------
# RETENCOES NA FONTE (ISS e tributos federais) -- NFS-e Nacional
# ----------------------------------------------------------------------
# A NFS-e Nacional NAO traz uma coluna "retencoes": o que ela traz sao
# INDICADORES de retencao (tpRetISSQN, tpRetPisCofins) e, separadamente,
# os VALORES (vISSQN, vPis, vCofins, vRetIRRF, vRetCSLL, vRetCP). Ler o
# valor sem olhar o indicador leva a erro grosseiro, porque:
#
#   * vISSQN existe em TODA nota tributada -- e o ISS devido pelo
#     prestador. So e ISS RETIDO quando tpRetISSQN = 2 ou 3.
#   * vPis/vCofins existem em muitas notas com tpRetPisCofins = 0 ou 3
#     (= nao retido): sao o PIS/COFINS da PROPRIA OPERACAO do prestador,
#     nao retencao do tomador. Confirmado nas notas reais: nesses casos
#     a nota fecha com vTotalRet = 0,00 apesar de vPis/vCofins
#     preenchidos.
#
# Regra implementada (validada contra vTotalRet informado pelo emissor
# em 100% das notas de 11/2026 dos clientes conferidos):
#     retido = ISS (se tpRetISSQN in 2,3)
#            + PIS + COFINS (se tpRetPisCofins in 1,2)
#            + IRRF + CSLL + CP/INSS (sempre que vierem preenchidos)

# tpRetISSQN -- Anexo I do layout da NFS-e Nacional.
TIPO_RETENCAO_ISSQN = {
    "1": "Nao retido",
    "2": "Retido pelo tomador",
    "3": "Retido pelo intermediario",
}

# tpRetPisCofins -- mesma tabela. O codigo "0" NAO consta da tabela
# oficial, mas e emitido por varios sistemas no lugar de "nao retido";
# tratamos como nao retido e sinalizamos na coluna, para o contador
# saber que aquele codigo veio fora do padrao.
TIPO_RETENCAO_PIS_COFINS = {
    "0": "Nao retido (codigo 0, fora da tabela oficial)",
    "1": "Retido pelo tomador",
    "2": "Retido pelo intermediario",
    "3": "Nao retido",
}
CODIGOS_PIS_COFINS_RETIDO = ("1", "2")
CODIGOS_ISSQN_RETIDO = ("2", "3")


def _float_ou_zero(texto):
    """Converte o texto de um campo de valor do XML em float (0.0 se vazio)."""
    try:
        return float(str(texto).replace(",", ".")) if str(texto).strip() else 0.0
    except ValueError:
        return 0.0


def _valor_ou_vazio(numero):
    """
    Devolve o numero para a planilha, ou "" quando e zero/ausente -- celula
    vazia le melhor do que uma coluna cheia de 0,00 que nao significa nada.
    """
    return numero if numero else ""


# Aliquotas da retencao conjunta das contribuicoes sociais (CSRF) --
# Lei 10.833/2003, art. 30: PIS 0,65% + COFINS 3,00% + CSLL 1,00% =
# 4,65%, recolhidas numa guia so (DARF 5952).
ALIQUOTA_CSRF_TOTAL = 4.65
ALIQUOTA_CSRF_PIS = 0.65
ALIQUOTA_CSRF_COFINS = 3.00
ALIQUOTA_CSRF_CSLL = 1.00


def detectar_csrf_agregada(valor_base, pis, cofins, csll, pis_informado=0.0, cofins_informado=0.0):
    """
    Muitos prestadores lancam os 4,65% da CSRF INTEIROS no campo da
    CSLL, deixando PIS e COFINS em branco. Quem le a nota de forma
    literal recolhe DARF 5987 (CSLL isolada) de 4,65% -- errado -- em
    vez do DARF 5952, e ainda deixa de informar PIS e COFINS na EFD.

    Esta funcao detecta o caso pelo percentual: CSLL sozinha equivalente
    a 4,65% do valor do servico (CSLL real e 1%). Devolve o texto do
    aviso com a decomposicao, ou "" quando nao e o caso.
    """
    if not valor_base or not csll or pis or cofins:
        return ""
    percentual = csll / valor_base * 100
    if abs(percentual - ALIQUOTA_CSRF_TOTAL) > 0.02:
        return ""
    pis_calculado = valor_base * ALIQUOTA_CSRF_PIS / 100
    cofins_calculado = valor_base * ALIQUOTA_CSRF_COFINS / 100
    confere = (pis_informado and cofins_informado
               and abs(pis_informado - pis_calculado) <= 0.02
               and abs(cofins_informado - cofins_calculado) <= 0.02)
    return (f"valor informado na CSLL ({csll:,.2f}) equivale a "
            f"{percentual:.2f}% do servico = CSRF AGREGADA, nao CSLL isolada. "
            f"Decomposicao: PIS {pis_calculado:,.2f} "
            f"+ COFINS {cofins_calculado:,.2f} "
            f"+ CSLL {valor_base * ALIQUOTA_CSRF_CSLL / 100:,.2f}"
            + (" (confere com os valores de PIS/COFINS informados na propria nota)"
               if confere else "")
            + ". Recolher em DARF 5952 (CSRF 4,65%), nao 5987")


def extrair_retencoes_nfse_nacional(inf_nfse):
    """
    Monta o bloco de retencoes de uma NFS-e Nacional. Devolve um dict
    pronto para virar colunas da planilha, mais as chaves internas
    (prefixo "_") usadas para montar a aba consolidada de retencoes.
    """
    def txt(caminho, base=inf_nfse):
        return extrair_texto(base, caminho, NS_NFSE) if base is not None else ""

    trib = inf_nfse.find("nfse:DPS/nfse:infDPS/nfse:valores/nfse:trib", NS_NFSE)

    tp_iss = txt("nfse:tribMun/nfse:tpRetISSQN", trib)
    tp_pis_cofins = txt("nfse:tribFed/nfse:piscofins/nfse:tpRetPisCofins", trib)
    cst_pis_cofins = txt("nfse:tribFed/nfse:piscofins/nfse:CST", trib)

    valor_iss = _float_ou_zero(txt("nfse:valores/nfse:vISSQN"))
    valor_pis = _float_ou_zero(txt("nfse:tribFed/nfse:piscofins/nfse:vPis", trib))
    valor_cofins = _float_ou_zero(txt("nfse:tribFed/nfse:piscofins/nfse:vCofins", trib))
    valor_irrf = _float_ou_zero(txt("nfse:tribFed/nfse:vRetIRRF", trib))
    valor_csll = _float_ou_zero(txt("nfse:tribFed/nfse:vRetCSLL", trib))
    valor_inss = _float_ou_zero(txt("nfse:tribFed/nfse:vRetCP", trib))
    total_informado = _float_ou_zero(txt("nfse:valores/nfse:vTotalRet"))

    iss_retido = valor_iss if tp_iss in CODIGOS_ISSQN_RETIDO else 0.0
    pis_cofins_retido = tp_pis_cofins in CODIGOS_PIS_COFINS_RETIDO
    pis_retido = valor_pis if pis_cofins_retido else 0.0
    cofins_retido = valor_cofins if pis_cofins_retido else 0.0

    total_calculado = round(iss_retido + pis_retido + cofins_retido
                            + valor_irrf + valor_csll + valor_inss, 2)

    nomes = []
    if iss_retido:
        nomes.append("ISS")
    if pis_retido:
        nomes.append("PIS")
    if cofins_retido:
        nomes.append("COFINS")
    if valor_csll:
        nomes.append("CSLL")
    if valor_irrf:
        nomes.append("IRRF")
    if valor_inss:
        nomes.append("INSS")

    # CSRF (Lei 10.833/2003, art. 30): PIS+COFINS+CSLL retidos juntos,
    # no total de 4,65%. Quando os tres aparecem, vale avisar que a
    # guia e uma so (codigo 5952).
    if {"PIS", "COFINS", "CSLL"} <= set(nomes):
        nomes.append("(CSRF 4,65% = PIS+COFINS+CSLL)")

    valor_servico = _float_ou_zero(
        extrair_texto(inf_nfse, "nfse:DPS/nfse:infDPS/nfse:valores/nfse:vServPrest/nfse:vServ", NS_NFSE))
    aviso_csrf = detectar_csrf_agregada(valor_servico, pis_retido, cofins_retido, valor_csll,
                                        pis_informado=valor_pis, cofins_informado=valor_cofins)

    alertas = []
    if aviso_csrf:
        alertas.append(aviso_csrf)
    if total_informado and abs(total_informado - total_calculado) > 0.02:
        alertas.append(f"vTotalRet da nota = {total_informado:.2f}, "
                       f"soma dos tributos retidos = {total_calculado:.2f}")
    if tp_pis_cofins and tp_pis_cofins not in TIPO_RETENCAO_PIS_COFINS:
        alertas.append(f"tpRetPisCofins = '{tp_pis_cofins}' nao consta da tabela do layout")
    if pis_cofins_retido and not (valor_pis or valor_cofins):
        alertas.append("nota indica PIS/COFINS retido mas nao informou os valores")
    if pis_cofins_retido and (valor_pis or valor_cofins) and not total_informado:
        alertas.append(f"nota marca PIS/COFINS como retido (tpRetPisCofins = {tp_pis_cofins}) "
                       "mas nao informou vTotalRet -- confirmar com o prestador antes de recolher")
    if (valor_pis or valor_cofins) and not pis_cofins_retido and not aviso_csrf:
        alertas.append("vPis/vCofins informados sao da operacao do prestador "
                       "(tpRetPisCofins = nao retido) -- NAO sao retencao")

    return {
        "ISS Retido? (tpRetISSQN)": TIPO_RETENCAO_ISSQN.get(tp_iss, tp_iss),
        "Valor do ISS Retido": _valor_ou_vazio(iss_retido),
        "PIS/COFINS Retido? (tpRetPisCofins)": TIPO_RETENCAO_PIS_COFINS.get(tp_pis_cofins, tp_pis_cofins),
        "CST PIS/COFINS": cst_pis_cofins,
        "PIS Retido": _valor_ou_vazio(pis_retido),
        "COFINS Retido": _valor_ou_vazio(cofins_retido),
        "CSLL Retido (vRetCSLL)": _valor_ou_vazio(valor_csll),
        "IRRF Retido (vRetIRRF)": _valor_ou_vazio(valor_irrf),
        "INSS Retido (vRetCP)": _valor_ou_vazio(valor_inss),
        "Total Retido (calculado)": _valor_ou_vazio(total_calculado),
        "Total Retido Informado na Nota (vTotalRet)": _valor_ou_vazio(total_informado),
        "Tributos Retidos": " + ".join(nomes),
        "PIS/COFINS da Operacao (nao retido)": _valor_ou_vazio(
            round(valor_pis + valor_cofins, 2) if not pis_cofins_retido else 0.0),
        "Alerta de Retencao": " | ".join(alertas),
        "_iss": iss_retido,
        "_pis": pis_retido,
        "_cofins": cofins_retido,
        "_csll": valor_csll,
        "_irrf": valor_irrf,
        "_inss": valor_inss,
        "_total_retido": total_calculado,
        "_csrf_agregada": bool(aviso_csrf),
    }


# ----------------------------------------------------------------------
# REFORMA TRIBUTARIA DO CONSUMO (RTC) -- IBS, CBS e IS na NFS-e
# ----------------------------------------------------------------------
# Em 2026 (fase de teste da EC 132/2023 + LC 214/2025) a NFS-e ja vem
# com o grupo IBSCBS preenchido, com as aliquotas simbolicas de
# IBS 0,10% (parte estadual) e CBS 0,90%. Nessa fase os valores NAO
# somam ao total da nota (ha compensacao com PIS/COFINS) -- observe que
# vTotNF continua igual ao vServ.
#
# A partir de 01/01/2027 a CBS passa a ser EFETIVAMENTE exigida (e o
# PIS/COFINS e extinto), e as aliquotas deixam de ser simbolicas. Por
# isso o programa le os campos e os guarda em aba propria: assim o
# escritorio ja acompanha, nota por nota, o que vai virar imposto de
# verdade no ano que vem.
#
# Fundamento dos campos: NT SE/CGNFS-e no 009 (Anexo VI - leiaute) e
# Anexo VII/VIII (cClassTrib e cIndOp).

def extrair_reforma_tributaria_nfse(inf_nfse):
    """
    Le o grupo IBSCBS de uma NFS-e Nacional (IBS, CBS e, quando houver,
    Imposto Seletivo). Devolve None quando a nota nao tem o grupo --
    nesse caso ela nao entra na aba da Reforma Tributaria.
    """
    grupo_fisco = inf_nfse.find("nfse:IBSCBS", NS_NFSE)
    grupo_dps = inf_nfse.find("nfse:DPS/nfse:infDPS/nfse:IBSCBS", NS_NFSE)
    if grupo_fisco is None and grupo_dps is None:
        return None

    def f(caminho):
        return extrair_texto(grupo_fisco, caminho, NS_NFSE) if grupo_fisco is not None else ""

    def d(caminho):
        return extrair_texto(grupo_dps, caminho, NS_NFSE) if grupo_dps is not None else ""

    valor_ibs_uf = _float_ou_zero(f("nfse:totCIBS/nfse:gIBS/nfse:gIBSUFTot/nfse:vIBSUF"))
    valor_ibs_mun = _float_ou_zero(f("nfse:totCIBS/nfse:gIBS/nfse:gIBSMunTot/nfse:vIBSMun"))
    valor_ibs_total = _float_ou_zero(f("nfse:totCIBS/nfse:gIBS/nfse:vIBSTot"))
    valor_cbs = _float_ou_zero(f("nfse:totCIBS/nfse:gCBS/nfse:vCBS"))
    # Imposto Seletivo: raro em servico, mas previsto no leiaute.
    valor_is = _float_ou_zero(extrair_texto(inf_nfse, ".//nfse:gIS/nfse:vIS", NS_NFSE))

    return {
        "CST IBS/CBS": d("nfse:valores/nfse:trib/nfse:gIBSCBS/nfse:CST"),
        "Classificacao Tributaria (cClassTrib)": d("nfse:valores/nfse:trib/nfse:gIBSCBS/nfse:cClassTrib"),
        "Indicador de Operacao (cIndOp)": d("nfse:cIndOp"),
        "Finalidade (finNFSe)": d("nfse:finNFSe"),
        "Destinatario (indDest)": d("nfse:indDest"),
        "Consumidor Final (indFinal)": d("nfse:indFinal"),
        "Municipio de Incidencia": (f("nfse:xLocalidadeIncid")
                                    or f("nfse:cLocalidadeIncid")),
        "Base de Calculo IBS/CBS": _float_ou_zero(f("nfse:valores/nfse:vBC")) or "",
        "Aliquota IBS Estadual %": f("nfse:valores/nfse:uf/nfse:pIBSUF"),
        "Aliquota Efetiva IBS Estadual %": f("nfse:valores/nfse:uf/nfse:pAliqEfetUF"),
        "Reducao Aliquota IBS Estadual %": f("nfse:valores/nfse:uf/nfse:pRedAliqUF"),
        "Valor IBS Estadual": _valor_ou_vazio(valor_ibs_uf),
        "Aliquota IBS Municipal %": f("nfse:valores/nfse:mun/nfse:pIBSMun"),
        "Aliquota Efetiva IBS Municipal %": f("nfse:valores/nfse:mun/nfse:pAliqEfetMun"),
        "Reducao Aliquota IBS Municipal %": f("nfse:valores/nfse:mun/nfse:pRedAliqMun"),
        "Valor IBS Municipal": _valor_ou_vazio(valor_ibs_mun),
        "Valor IBS Total": _valor_ou_vazio(valor_ibs_total),
        "Aliquota CBS %": f("nfse:valores/nfse:fed/nfse:pCBS"),
        "Aliquota Efetiva CBS %": f("nfse:valores/nfse:fed/nfse:pAliqEfetCBS"),
        "Reducao Aliquota CBS %": f("nfse:valores/nfse:fed/nfse:pRedAliqCBS"),
        "Valor CBS": _valor_ou_vazio(valor_cbs),
        "Imposto Seletivo (vIS)": _valor_ou_vazio(valor_is),
        "Total IBS + CBS + IS": _valor_ou_vazio(round(valor_ibs_total + valor_cbs + valor_is, 2)),
        "Valor Total do Documento (vTotNF)": _float_ou_zero(f("nfse:totCIBS/nfse:vTotNF")) or "",
        "Reembolso/Repasse (vCalcReeRepRes)": _float_ou_zero(
            f("nfse:valores/nfse:vCalcReeRepRes")) or "",
        "_total_rtc": round(valor_ibs_total + valor_cbs + valor_is, 2),
    }


def _processar_nfse(root, nome_arquivo):
    """
    Extrai os campos de uma NFS-e Nacional (Nota Fiscal de Servico no
    padrao nacional, layout do Ambiente de Dados Nacional/ADN) ja
    identificada. Devolve o dicionario de dados, ou None se a tag
    infNFSe nao for encontrada.
    """
    inf_nfse = root.find(".//nfse:infNFSe", NS_NFSE)
    if inf_nfse is None:
        return None

    def txt(caminho):
        return extrair_texto(inf_nfse, caminho, NS_NFSE)

    dhProc = txt("nfse:dhProc")
    id_attr = inf_nfse.get("Id", "")

    retencoes = extrair_retencoes_nfse_nacional(inf_nfse)
    reforma = extrair_reforma_tributaria_nfse(inf_nfse)

    dados = {
        "Chave/Id da NFS-e": id_attr,
        "Numero da NFS-e (nNFSe)": txt("nfse:nNFSe"),
        "Data de Emissao": extrair_data_emissao_formatada(dhProc),
        "Data/Hora de Processamento (dhProc)": dhProc,
        "Competencia (dCompet)": txt("nfse:DPS/nfse:infDPS/nfse:dCompet"),
        "Local de Emissao": txt("nfse:xLocEmi"),
        "CNPJ Prestador (emit)": txt("nfse:emit/nfse:CNPJ"),
        "Nome Prestador (emit/xNome)": txt("nfse:emit/nfse:xNome"),
        "CNPJ/CPF Tomador (toma)": (
            txt("nfse:DPS/nfse:infDPS/nfse:toma/nfse:CNPJ")
            or txt("nfse:DPS/nfse:infDPS/nfse:toma/nfse:CPF")
        ),
        "Nome Tomador (toma/xNome)": txt("nfse:DPS/nfse:infDPS/nfse:toma/nfse:xNome"),
        "Descricao do Servico": txt("nfse:DPS/nfse:infDPS/nfse:serv/nfse:cServ/nfse:xDescServ"),
        "Valor do Servico (vServ)": txt("nfse:DPS/nfse:infDPS/nfse:valores/nfse:vServPrest/nfse:vServ"),
        "Base de Calculo ISS (vBC)": txt("nfse:valores/nfse:vBC"),
        "Aliquota ISS % (pAliqAplic)": txt("nfse:valores/nfse:pAliqAplic"),
        "Valor do ISS (vISSQN)": txt("nfse:valores/nfse:vISSQN"),
        "Valor Liquido (vLiq)": txt("nfse:valores/nfse:vLiq"),
        "Informacoes Complementares": txt("nfse:DPS/nfse:infDPS/nfse:serv/nfse:infoCompl/nfse:xInfComp"),
        "Arquivo de Origem": nome_arquivo,
    }

    # Retencoes entram no meio da linha, logo depois do ISS devido, para
    # ficarem lado a lado na planilha (e nao escondidas no fim).
    posicao = list(dados.items())
    indice_iss = [i for i, (k, _) in enumerate(posicao) if k == "Valor do ISS (vISSQN)"][0]
    colunas_publicas = {k: v for k, v in retencoes.items() if not k.startswith("_")}
    dados = dict(posicao[:indice_iss + 1]) | colunas_publicas | dict(posicao[indice_iss + 1:])

    # Resumo da Reforma Tributaria na propria linha da nota (o detalhe
    # completo vai para a aba "Reforma Tributaria (IBS-CBS-IS)").
    dados["Tem IBS/CBS (Reforma)?"] = "Sim" if reforma else "Nao"
    dados["Total IBS + CBS + IS"] = _valor_ou_vazio(reforma["_total_rtc"]) if reforma else ""

    # Chaves internas (prefixo "_"): nao viram coluna, sao usadas para
    # montar as abas consolidadas de retencoes e da Reforma Tributaria.
    dados["_retencoes"] = retencoes
    dados["_reforma"] = reforma
    return dados


def _processar_nfse_abrasf(root, nome_arquivo):
    """
    Extrai os campos de uma NFS-e MUNICIPAL no padrao ABRASF (ex.:
    Nota Fiscal Paulistana, e notas de servico de Campinas, Guarulhos,
    Barueri, Rio de Janeiro etc.). Devolve o dicionario de dados, ou
    None se a tag InfNfse nao for encontrada.

    Cada campo e buscado em mais de um caminho possivel, porque o
    ABRASF tem duas geracoes de layout: na 2.x os dados do servico e do
    tomador ficam dentro de DeclaracaoPrestacaoServico, na 1.x ficam
    direto em InfNfse (Servico / TomadorServico).
    """
    inf = root.find(".//a:InfNfse", NS_ABRASF)
    if inf is None:
        return None

    def primeiro(*caminhos):
        for caminho in caminhos:
            valor = extrair_texto(inf, caminho, NS_ABRASF)
            if valor:
                return valor
        return ""

    data_emissao = primeiro("a:DataEmissao")

    codigo_municipio = primeiro(
        "a:OrgaoGerador/a:CodigoMunicipio",
        ".//a:Servico/a:MunicipioIncidencia",
        ".//a:Servico/a:CodigoMunicipio",
        "a:PrestadorServico/a:Endereco/a:CodigoMunicipio",
    )
    if codigo_municipio == CODIGO_MUNICIPIO_SAO_PAULO:
        municipio = "SAO PAULO (Nota Fiscal Paulistana)"
    else:
        municipio = codigo_municipio

    # A discriminacao costuma vir com varias quebras de linha (formatada
    # para impressao); junta tudo numa linha so pra caber na celula.
    discriminacao = " ".join(primeiro(".//a:Servico/a:Discriminacao").split())

    iss_retido = primeiro(".//a:Servico/a:IssRetido")
    iss_retido = {"1": "Sim", "2": "Nao"}.get(iss_retido, iss_retido)

    dados = {
        "Numero da NFS-e": primeiro("a:Numero"),
        "Codigo de Verificacao": primeiro("a:CodigoVerificacao"),
        "Data de Emissao": extrair_data_emissao_formatada(data_emissao),
        "Data/Hora de Emissao": data_emissao,
        "Competencia": primeiro(".//a:InfDeclaracaoPrestacaoServico/a:Competencia", "a:Competencia"),
        "Municipio": municipio,
        "CNPJ/CPF Prestador": primeiro(
            "a:PrestadorServico/a:IdentificacaoPrestador/a:CpfCnpj/a:Cnpj",
            "a:PrestadorServico/a:IdentificacaoPrestador/a:CpfCnpj/a:Cpf",
            "a:PrestadorServico/a:IdentificacaoPrestador/a:Cnpj",
            ".//a:Prestador/a:CpfCnpj/a:Cnpj",
            ".//a:Prestador/a:CpfCnpj/a:Cpf",
        ),
        "Nome Prestador": primeiro("a:PrestadorServico/a:RazaoSocial"),
        "CNPJ/CPF Tomador": primeiro(
            ".//a:Tomador/a:IdentificacaoTomador/a:CpfCnpj/a:Cnpj",
            ".//a:Tomador/a:IdentificacaoTomador/a:CpfCnpj/a:Cpf",
            ".//a:TomadorServico/a:IdentificacaoTomador/a:CpfCnpj/a:Cnpj",
            ".//a:TomadorServico/a:IdentificacaoTomador/a:CpfCnpj/a:Cpf",
        ),
        "Nome Tomador": primeiro(".//a:Tomador/a:RazaoSocial", ".//a:TomadorServico/a:RazaoSocial"),
        "Item da Lista de Servico": primeiro(".//a:Servico/a:ItemListaServico"),
        "Descricao do Servico (Discriminacao)": discriminacao,
        # Equivalente municipal das "Informacoes Complementares" da NF-e.
        "Outras Informacoes": " ".join(primeiro("a:OutrasInformacoes").split()),
        "Valor dos Servicos": primeiro(".//a:Servico/a:Valores/a:ValorServicos"),
        "Base de Calculo ISS": primeiro("a:ValoresNfse/a:BaseCalculo", ".//a:Servico/a:Valores/a:BaseCalculo"),
        "Aliquota ISS": primeiro("a:ValoresNfse/a:Aliquota", ".//a:Servico/a:Valores/a:Aliquota"),
        "Valor do ISS": primeiro("a:ValoresNfse/a:ValorIss", ".//a:Servico/a:Valores/a:ValorIss"),
        "ISS Retido": iss_retido,
        # Retencoes federais -- so vem preenchidas quando o tomador retem
        # o tributo; em branco = nao houve retencao informada na nota.
        "PIS Retido": primeiro(".//a:Servico/a:Valores/a:ValorPis"),
        "COFINS Retido": primeiro(".//a:Servico/a:Valores/a:ValorCofins"),
        "CSLL Retido": primeiro(".//a:Servico/a:Valores/a:ValorCsll"),
        "IR Retido": primeiro(".//a:Servico/a:Valores/a:ValorIr"),
        "INSS Retido": primeiro(".//a:Servico/a:Valores/a:ValorInss"),
        # Muitas prefeituras (inclusive SP, em boa parte das notas) NAO
        # informam o valor liquido -- nesse caso a celula fica em branco
        # (nao e calculado aqui, para nao mostrar um valor que nao esta
        # na nota).
        "Valor Liquido": primeiro("a:ValoresNfse/a:ValorLiquidoNfse", ".//a:Servico/a:Valores/a:ValorLiquidoNfse"),
        "Arquivo de Origem": nome_arquivo,
    }

    # ---- Totalizacao das retencoes (ABRASF) --------------------------
    # No ABRASF o ISS retido tem campo proprio em algumas prefeituras
    # (ValorIssRetido); nas que nao tem, o ISS retido e o proprio
    # ValorIss quando a flag IssRetido = 1 (Sim).
    iss_retido_valor = _float_ou_zero(primeiro(".//a:Servico/a:Valores/a:ValorIssRetido"))
    if not iss_retido_valor and iss_retido == "Sim":
        iss_retido_valor = _float_ou_zero(dados["Valor do ISS"])

    valores_retidos = {
        "ISS": iss_retido_valor,
        "PIS": _float_ou_zero(dados["PIS Retido"]),
        "COFINS": _float_ou_zero(dados["COFINS Retido"]),
        "CSLL": _float_ou_zero(dados["CSLL Retido"]),
        "IRRF": _float_ou_zero(dados["IR Retido"]),
        "INSS": _float_ou_zero(dados["INSS Retido"]),
    }
    total_retido = round(sum(valores_retidos.values()), 2)
    nomes_retidos = [nome for nome, valor in valores_retidos.items() if valor]
    if {"PIS", "COFINS", "CSLL"} <= set(nomes_retidos):
        nomes_retidos.append("(CSRF 4,65% = PIS+COFINS+CSLL)")

    aviso_csrf = detectar_csrf_agregada(_float_ou_zero(dados["Valor dos Servicos"]),
                                        valores_retidos["PIS"], valores_retidos["COFINS"],
                                        valores_retidos["CSLL"])
    dados["Valor do ISS Retido"] = _valor_ou_vazio(iss_retido_valor)
    dados["Total Retido"] = _valor_ou_vazio(total_retido)
    dados["Tributos Retidos"] = " + ".join(nomes_retidos)
    dados["_retencoes"] = {
        "_iss": valores_retidos["ISS"],
        "_pis": valores_retidos["PIS"],
        "_cofins": valores_retidos["COFINS"],
        "_csll": valores_retidos["CSLL"],
        "_irrf": valores_retidos["IRRF"],
        "_inss": valores_retidos["INSS"],
        "_total_retido": total_retido,
        "_csrf_agregada": bool(aviso_csrf),
        "Alerta de Retencao": aviso_csrf,
    }
    dados["Alerta de Retencao"] = aviso_csrf
    return dados



# ----------------------------------------------------------------------
# ABA CONSOLIDADA DE RETENCOES
# ----------------------------------------------------------------------
# Junta, numa unica tabela, TODA nota do lote que tenha algum tributo
# retido na fonte -- venha ela de NFS-e Nacional (XML), NFS-e Municipal
# ABRASF/Paulistana (XML), NFS-e lida de PDF ou NF-e. E essa a aba que o
# escritorio usa para conferir as guias do mes:
#
#   DARF 5952 (CSRF) .... PIS + COFINS + CSLL retidos (4,65%)
#   DARF 1708 / 3280 .... IRRF sobre servico
#   GPS / DARF 2631 ..... INSS retido (11% cessao de mao de obra)
#   Guia municipal ...... ISS retido pelo tomador
#
# Nota CANCELADA entra na aba tambem, mas marcada: retencao de nota
# cancelada nao e recolhida, e se a linha simplesmente desaparecesse
# ninguem perceberia que ela existiu.

# Codigos de recolhimento da retencao na fonte entre PESSOAS JURIDICAS
# de direito privado (Lei 10.833/2003, art. 30, e IN RFB 459/2004).
# Orgaos publicos usam a IN RFB 1.234/2012, com codigos proprios (6190
# e familia) -- por isso a coluna se chama "sugestao".
def _codigos_de_recolhimento(pis, cofins, csll, irrf, inss, iss, csrf_agregada=False):
    """Monta o texto da coluna 'Codigo de Recolhimento (sugestao)'."""
    codigos = []
    if csrf_agregada:
        # Os 4,65% vieram todos no campo da CSLL -- a guia e a da CSRF.
        codigos.append("DARF 5952 - CSRF 4,65% (valor veio agregado no campo da CSLL)")
    elif pis and cofins and csll:
        codigos.append("DARF 5952 - CSRF 4,65% (PIS+COFINS+CSLL)")
    else:
        if csll:
            codigos.append("DARF 5987 - CSLL isolada")
        if cofins:
            codigos.append("DARF 5960 - COFINS isolada")
        if pis:
            codigos.append("DARF 5979 - PIS isolado")
    if irrf:
        codigos.append("DARF 1708 - IRRF servico PJ")
    if inss:
        codigos.append("GPS 2631 - INSS retido 11%")
    if iss:
        codigos.append("Guia municipal - ISS retido pelo tomador")
    return " | ".join(codigos)


COLUNAS_ABA_RETENCOES = [
    "Origem do Documento", "Situacao", "Numero do Documento", "Data de Emissao",
    "CNPJ Prestador/Emitente", "Nome Prestador/Emitente",
    "CNPJ/CPF Tomador/Destinatario", "Nome Tomador/Destinatario",
    "Descricao", "Valor do Documento",
    "ISS Retido", "PIS Retido", "COFINS Retido", "CSLL Retido",
    "IRRF Retido", "INSS Retido",
    "CSRF (PIS+COFINS+CSLL)", "Total Retido",
    "Valor Liquido a Pagar (calculado)", "Valor Liquido Informado na Nota",
    "Tributos Retidos", "Codigo de Recolhimento (sugestao)",
    "Alerta / Observacao", "Arquivo de Origem",
]


def _linha_retencao(origem, dados, mapa):
    """
    Converte uma linha de qualquer uma das abas de notas na linha
    padronizada da aba de retencoes. 'mapa' diz qual coluna daquela aba
    corresponde a cada campo padrao.
    """
    retencoes = dados.get("_retencoes") or {}
    total = retencoes.get("_total_retido", 0.0)
    if not total:
        return None

    def valor(campo):
        chave = mapa.get(campo)
        return dados.get(chave, "") if chave else ""

    iss = retencoes.get("_iss", 0.0)
    pis = retencoes.get("_pis", 0.0)
    cofins = retencoes.get("_cofins", 0.0)
    csll = retencoes.get("_csll", 0.0)
    irrf = retencoes.get("_irrf", 0.0)
    inss = retencoes.get("_inss", 0.0)
    csrf = round(pis + cofins + csll, 2)

    valor_documento = _float_ou_zero(valor("valor"))
    liquido_informado = _float_ou_zero(valor("liquido"))
    liquido_calculado = round(valor_documento - total, 2) if valor_documento else 0.0

    alertas = [retencoes.get("Alerta de Retencao", "")]
    if liquido_informado and abs(liquido_informado - liquido_calculado) > 0.02:
        alertas.append(f"valor liquido informado na nota ({liquido_informado:,.2f}) "
                       f"nao desconta a retencao (valor - retido = {liquido_calculado:,.2f})")

    return {
        "Origem do Documento": origem,
        "Situacao": dados.get("Situacao", "Normal") or "Normal",
        "Numero do Documento": valor("numero"),
        "Data de Emissao": valor("data"),
        "CNPJ Prestador/Emitente": valor("cnpj_prestador"),
        "Nome Prestador/Emitente": valor("prestador"),
        "CNPJ/CPF Tomador/Destinatario": valor("cnpj_tomador"),
        "Nome Tomador/Destinatario": valor("tomador"),
        "Descricao": valor("descricao"),
        "Valor do Documento": _valor_ou_vazio(valor_documento),
        "ISS Retido": _valor_ou_vazio(iss),
        "PIS Retido": _valor_ou_vazio(pis),
        "COFINS Retido": _valor_ou_vazio(cofins),
        "CSLL Retido": _valor_ou_vazio(csll),
        "IRRF Retido": _valor_ou_vazio(irrf),
        "INSS Retido": _valor_ou_vazio(inss),
        "CSRF (PIS+COFINS+CSLL)": _valor_ou_vazio(csrf),
        "Total Retido": total,
        "Valor Liquido a Pagar (calculado)": _valor_ou_vazio(liquido_calculado),
        "Valor Liquido Informado na Nota": _valor_ou_vazio(liquido_informado),
        "Tributos Retidos": dados.get("Tributos Retidos", ""),
        "Codigo de Recolhimento (sugestao)": _codigos_de_recolhimento(
            pis, cofins, csll, irrf, inss, iss,
            csrf_agregada=retencoes.get("_csrf_agregada", False)),
        "Alerta / Observacao": " | ".join(
            parte for parte in alertas + [dados.get("Cancelamento", ""),
                                          dados.get("Avisos", "")] if parte),
        "Arquivo de Origem": dados.get("Arquivo de Origem", ""),
    }


_MAPA_RET_NFSE_NACIONAL = {
    "numero": "Numero da NFS-e (nNFSe)", "data": "Data de Emissao",
    "cnpj_prestador": "CNPJ Prestador (emit)", "prestador": "Nome Prestador (emit/xNome)",
    "cnpj_tomador": "CNPJ/CPF Tomador (toma)", "tomador": "Nome Tomador (toma/xNome)",
    "descricao": "Descricao do Servico", "valor": "Valor do Servico (vServ)",
    "liquido": "Valor Liquido (vLiq)",
}
_MAPA_RET_NFSE_ABRASF = {
    "numero": "Numero da NFS-e", "data": "Data de Emissao",
    "cnpj_prestador": "CNPJ/CPF Prestador", "prestador": "Nome Prestador",
    "cnpj_tomador": "CNPJ/CPF Tomador", "tomador": "Nome Tomador",
    "descricao": "Descricao do Servico (Discriminacao)", "valor": "Valor dos Servicos",
    "liquido": "Valor Liquido",
}
_MAPA_RET_NFE = {
    "numero": "Numero da Nota (nNF)", "data": "Data de Emissao",
    "cnpj_prestador": "CNPJ Emitente", "prestador": "Nome Emitente (xNome)",
    "cnpj_tomador": "CNPJ/CPF do Comprador", "tomador": "Nome do Comprador (dest/xNome)",
    "descricao": "Descricao dos Produtos", "valor": "Valor Total da Nota (vNF)",
    "liquido": None,
}


def montar_aba_retencoes(linhas_nfse, linhas_nfse_abrasf, linhas_nfse_pdf,
                         linhas_nfe, linhas_nfce):
    """
    Devolve a lista de linhas da aba "Retencoes (ISS e Federais)" --
    somente notas com algum tributo retido, de todas as origens.
    """
    linhas = []
    for dados in linhas_nfse:
        linha = _linha_retencao("NFS-e Nacional (XML)", dados, _MAPA_RET_NFSE_NACIONAL)
        if linha:
            linhas.append(linha)
    for dados in linhas_nfse_abrasf:
        linha = _linha_retencao("NFS-e Municipal / Paulistana (XML)", dados, _MAPA_RET_NFSE_ABRASF)
        if linha:
            linhas.append(linha)
    for dados in linhas_nfe:
        linha = _linha_retencao("NF-e", dados, _MAPA_RET_NFE)
        if linha:
            linhas.append(linha)
    for dados in linhas_nfce:
        linha = _linha_retencao("NFC-e (Cupom Fiscal)", dados, _MAPA_RET_NFE)
        if linha:
            linhas.append(linha)

    # As notas lidas de PDF ja vem com os valores calculados pelo motor
    # de retencoes -- aqui so padronizamos os nomes das colunas.
    for dados in linhas_nfse_pdf:
        total = _float_ou_zero(dados.get("Total Retido"))
        if not total:
            continue
        pis = _float_ou_zero(dados.get("PIS Retido"))
        cofins = _float_ou_zero(dados.get("COFINS Retido"))
        csll = _float_ou_zero(dados.get("CSLL Retido"))
        linhas.append({
            "Origem do Documento": "NFS-e em PDF",
            "Situacao": dados.get("Situacao", "Normal") or "Normal",
            "Numero do Documento": dados.get("Numero da Nota", ""),
            "Data de Emissao": dados.get("Data de Emissao", ""),
            "CNPJ Prestador/Emitente": dados.get("CNPJ Prestador", ""),
            "Nome Prestador/Emitente": dados.get("Nome Prestador", ""),
            "CNPJ/CPF Tomador/Destinatario": dados.get("CNPJ Tomador", ""),
            "Nome Tomador/Destinatario": dados.get("Nome Tomador", ""),
            "Descricao": dados.get("Descricao do Servico", ""),
            "Valor do Documento": _valor_ou_vazio(_float_ou_zero(dados.get("Valor Total da Nota"))),
            "ISS Retido": _valor_ou_vazio(_float_ou_zero(dados.get("ISS Retido"))),
            "PIS Retido": _valor_ou_vazio(pis),
            "COFINS Retido": _valor_ou_vazio(cofins),
            "CSLL Retido": _valor_ou_vazio(csll),
            "IRRF Retido": _valor_ou_vazio(_float_ou_zero(dados.get("IRRF Retido"))),
            "INSS Retido": _valor_ou_vazio(_float_ou_zero(dados.get("INSS Retido"))),
            "CSRF (PIS+COFINS+CSLL)": _valor_ou_vazio(round(pis + cofins + csll, 2)),
            "Total Retido": total,
            "Valor Liquido a Pagar (calculado)": _valor_ou_vazio(
                _float_ou_zero(dados.get("Valor Liquido (pos retencao)"))),
            "Valor Liquido Informado na Nota": "",
            "Tributos Retidos": dados.get("Tributos Retidos", ""),
            "Codigo de Recolhimento (sugestao)": _codigos_de_recolhimento(
                pis, cofins, csll,
                _float_ou_zero(dados.get("IRRF Retido")),
                _float_ou_zero(dados.get("INSS Retido")),
                _float_ou_zero(dados.get("ISS Retido"))),
            "Alerta / Observacao": " | ".join(
                parte for parte in (dados.get("Avisos", ""), dados.get("Situacao do ISS", ""))
                if parte),
            "Arquivo de Origem": dados.get("Arquivo de Origem", ""),
        })
    return linhas


# ----------------------------------------------------------------------
# ABA DA REFORMA TRIBUTARIA (IBS / CBS / IS)
# ----------------------------------------------------------------------

COLUNAS_ABA_REFORMA = [
    "Tipo de Documento", "Situacao", "Numero do Documento", "Data de Emissao",
    "Competencia", "CNPJ Emitente/Prestador", "Nome Emitente/Prestador",
    "CNPJ/CPF Destinatario/Tomador", "Nome Destinatario/Tomador",
    "Descricao", "Valor do Documento",
    "CST IBS/CBS", "Classificacao Tributaria (cClassTrib)",
    "Indicador de Operacao (cIndOp)", "Base de Calculo IBS/CBS",
    "Aliquota IBS Estadual %", "Aliquota Efetiva IBS Estadual %",
    "Reducao Aliquota IBS Estadual %", "Valor IBS Estadual",
    "Aliquota IBS Municipal %", "Aliquota Efetiva IBS Municipal %",
    "Reducao Aliquota IBS Municipal %", "Valor IBS Municipal",
    "Valor IBS Total",
    "Aliquota CBS %", "Aliquota Efetiva CBS %", "Reducao Aliquota CBS %", "Valor CBS",
    "Imposto Seletivo (vIS)", "Total IBS + CBS + IS",
    "Credito Presumido IBS", "Credito Presumido CBS",
    "IBS/CBS Diferido (vDif)", "Devolucao de Tributo (vDevTrib)",
    "Base de Calculo do ICMS (vBC)", "IBS/CBS na base do ICMS (LC 87/96, art. 13)",
    "Municipio de Incidencia", "Valor Total do Documento (vTotNF)",
    "Finalidade (finNFSe)", "Destinatario (indDest)", "Consumidor Final (indFinal)",
    "Reembolso/Repasse (vCalcReeRepRes)",
    "O que vale neste ano", "Arquivo de Origem",
]

_IDENT_REFORMA_NFSE = {
    "Numero do Documento": "Numero da NFS-e (nNFSe)", "Data de Emissao": "Data de Emissao",
    "Competencia": "Competencia (dCompet)",
    "CNPJ Emitente/Prestador": "CNPJ Prestador (emit)",
    "Nome Emitente/Prestador": "Nome Prestador (emit/xNome)",
    "CNPJ/CPF Destinatario/Tomador": "CNPJ/CPF Tomador (toma)",
    "Nome Destinatario/Tomador": "Nome Tomador (toma/xNome)",
    "Descricao": "Descricao do Servico", "Valor do Documento": "Valor do Servico (vServ)",
    "_data_iso": "Data/Hora de Processamento (dhProc)",
}
_IDENT_REFORMA_NFE = {
    "Numero do Documento": "Numero da Nota (nNF)", "Data de Emissao": "Data de Emissao",
    "Competencia": None,
    "CNPJ Emitente/Prestador": "CNPJ Emitente",
    "Nome Emitente/Prestador": "Nome Emitente (xNome)",
    "CNPJ/CPF Destinatario/Tomador": "CNPJ/CPF do Comprador",
    "Nome Destinatario/Tomador": "Nome do Comprador (dest/xNome)",
    "Descricao": "Descricao dos Produtos", "Valor do Documento": "Valor Total da Nota (vNF)",
    "_data_iso": "Data/Hora de Emissao (dhEmi)",
}


def montar_aba_reforma_tributaria(linhas_nfse, linhas_nfe, linhas_nfce):
    """
    Devolve as linhas da aba "Reforma Tributaria (IBS-CBS-IS)" -- uma
    linha por documento (NFS-e, NF-e ou NFC-e) que ja traz o grupo
    IBSCBS no XML, com os valores de IBS, CBS e Imposto Seletivo e uma
    coluna explicando o que aquele valor significa no ano da emissao.
    """
    linhas = []
    for rotulo, lista, ident in (
        ("NFS-e Nacional", linhas_nfse, _IDENT_REFORMA_NFSE),
        ("NF-e", linhas_nfe, _IDENT_REFORMA_NFE),
        ("NFC-e (Cupom Fiscal)", linhas_nfce, _IDENT_REFORMA_NFE),
    ):
        for dados in lista:
            reforma = dados.get("_reforma")
            if not reforma:
                continue
            linha = {"Tipo de Documento": rotulo,
                     "Situacao": dados.get("Situacao", "Normal") or "Normal"}
            for campo, origem in ident.items():
                if campo.startswith("_"):
                    continue
                linha[campo] = dados.get(origem, "") if origem else ""
            linha.update({k: v for k, v in reforma.items() if not k.startswith("_")})
            linha["O que vale neste ano"] = observacao_fase_reforma(
                dados.get(ident["_data_iso"], "") or dados.get("Data de Emissao", ""))
            linha["Arquivo de Origem"] = dados.get("Arquivo de Origem", "")
            linhas.append(linha)
    return linhas


def _chave_unica_documento(tipo, dados):
    """
    Identificador unico de um documento fiscal, para detectar o MESMO
    documento lido mais de uma vez (ex.: o XML solto na pasta e a
    copia dele dentro de um .zip, ou pastas copiadas). Devolve None se
    o documento nao tiver chave (nesse caso nao da pra afirmar que e
    repetido, entao ele entra normalmente).
    """
    if tipo in ("nfe", "nfce"):
        chave = dados.get("Chave de Acesso (chNFe)")
    elif tipo == "cte":
        chave = dados.get("Chave de Acesso (chCTe)")
    elif tipo == "nfse":
        chave = dados.get("Chave/Id da NFS-e")
    elif tipo == "nfse_abrasf":
        partes = [dados.get("CNPJ/CPF Prestador"), dados.get("Numero da NFS-e"), dados.get("Codigo de Verificacao")]
        chave = "|".join(partes) if all(partes) else None
    else:
        chave = None
    return f"{tipo}:{chave}" if chave else None


def processar_arquivo_xml(fonte, callback_log=print):
    """
    Le um XML e devolve uma tupla
    (tipo_documento, dados, linhas_parcelas, linha_condicao_pagamento):

        tipo_documento            -> "nfe", "nfce" (Cupom Fiscal), "cte",
                                      "nfse", ou None se o arquivo nao
                                      foi reconhecido/nao pode ser lido
                                      (motivo ja avisado via callback_log)
        dados                     -> dicionario com os campos do
                                      documento (o formato depende do
                                      tipo -- ver _processar_nfe/_cte/_nfse)
        linhas_parcelas           -> lista de dicts com as parcelas da
                                      fatura/duplicata -- so preenchida
                                      para NF-e/NFC-e, vazia para os demais
        linha_condicao_pagamento  -> dict com a condicao de pagamento
                                      reconhecida no texto -- so
                                      preenchida para NF-e/NFC-e, None
                                      para os demais
        linhas_itens              -> lista de dicts, uma por item/produto
                                      da nota -- so preenchida para
                                      NF-e/NFC-e, vazia para os demais

    Quando 'tipo_documento' vem None, os demais valores vem None/[]/None/[].

    'fonte' aceita dois formatos (ver listar_fontes_xml):
        - uma string: caminho de um arquivo .xml solto no disco
        - uma tupla ("zip", caminho_do_zip, nome_interno): um .xml que
          esta DENTRO de um arquivo .zip, sem precisar extrair primeiro
    """
    root, nome_arquivo = _ler_xml_da_fonte(fonte, callback_log)
    if root is None:
        return None, None, [], None, []

    tipo = identificar_tipo_documento(root)

    if tipo in ("nfe", "nfce"):
        # NFC-e (Cupom Fiscal) usa exatamente a mesma extracao da NF-e
        # -- so muda a aba pra onde vai (ver identificar_tipo_documento).
        dados, linhas_parcelas, linha_condicao, linhas_itens = _processar_nfe(root, nome_arquivo)
        if dados is None:
            nome_tipo = "NFC-e" if tipo == "nfce" else "NF-e"
            callback_log(f"[AVISO] Arquivo '{nome_arquivo}' nao parece ser uma {nome_tipo} valida (tag infNFe nao encontrada).")
            return None, None, [], None, []
        return tipo, dados, linhas_parcelas, linha_condicao, linhas_itens

    if tipo == "cte":
        dados = _processar_cte(root, nome_arquivo)
        if dados is None:
            callback_log(f"[AVISO] Arquivo '{nome_arquivo}' nao parece ser um CT-e valido (tag infCte nao encontrada).")
            return None, None, [], None, []
        return "cte", dados, [], None, []

    if tipo == "nfse":
        dados = _processar_nfse(root, nome_arquivo)
        if dados is None:
            callback_log(f"[AVISO] Arquivo '{nome_arquivo}' nao parece ser uma NFS-e valida (tag infNFSe nao encontrada).")
            return None, None, [], None, []
        return "nfse", dados, [], None, []

    if tipo == "evento_cancelamento":
        chave = extrair_texto(root, ".//nfse:chNFSe", NS_NFSE)
        return "evento_cancelamento", {
            "Chave da Nota Cancelada": chave,
            "Motivo": extrair_texto(root, ".//nfse:xMotivo", NS_NFSE),
            "Data do Cancelamento": extrair_data_emissao_formatada(
                extrair_texto(root, ".//nfse:dhEvento", NS_NFSE)
                or extrair_texto(root, ".//nfse:dhProc", NS_NFSE)),
            "Arquivo de Origem": nome_arquivo,
        }, [], None, []

    if tipo == "nfse_abrasf":
        dados = _processar_nfse_abrasf(root, nome_arquivo)
        if dados is None:
            callback_log(f"[AVISO] Arquivo '{nome_arquivo}' nao parece ser uma NFS-e municipal valida (tag InfNfse nao encontrada).")
            return None, None, [], None, []
        return "nfse_abrasf", dados, [], None, []

    callback_log(f"[AVISO] Arquivo '{nome_arquivo}' nao e um XML de NF-e, NFC-e, CT-e ou NFS-e reconhecido.")
    return None, None, [], None, []


def _processar_pdf_nfse(caminho_pdf, callback_log=print):
    """
    Le uma NFS-e em PDF usando o motor de retencoes (ver
    motor_retencoes.py) e devolve uma lista de dicts, um por nota --
    um mesmo PDF pode trazer varias notas (relatorios e taloes).

    PDF que nao e NFS-e (ex.: um DANFE de NF-e, um contrato) e
    descartado em silencio: o motor devolve um registro sem numero e
    sem valor, e nao faz sentido poluir a planilha com ele.
    """
    nome_arquivo = os.path.basename(caminho_pdf)
    try:
        notas = motor_retencoes.analisar_arquivo(_caminho_longo_windows(caminho_pdf))
    except Exception as erro:  # PDF corrompido/protegido nao derruba o lote
        callback_log(f"[AVISO] Nao foi possivel ler o PDF '{nome_arquivo}': {erro}")
        return []

    linhas = []
    for nota in notas:
        # PDF que nao e nota de servico (DANFE de NF-e, extrato de
        # DUIMP, contrato...) e descartado SEM AVISO: as pastas dos
        # clientes estao cheias deles, e avisar um por um so encheria
        # o log de ruido sobre arquivos que nunca deveriam entrar aqui.
        if nota.get("nao_e_nfse"):
            continue
        if nota.get("erro"):
            callback_log(f"[AVISO] PDF '{nome_arquivo}': {nota['erro']}")
            continue
        if not nota.get("numero_nota") and not nota.get("_valor_total_float"):
            continue  # nao era uma NFS-e

        linhas.append({
            "Arquivo de Origem": nome_arquivo,
            "Pagina(s)": nota.get("paginas", ""),
            "Layout": nota.get("layout", ""),
            "Situacao": nota.get("situacao", "Normal"),
            "Numero da Nota": nota.get("numero_nota", ""),
            "Data de Emissao": nota.get("data_emissao", ""),
            "CNPJ Prestador": nota.get("cnpj_prestador", ""),
            "Nome Prestador": nota.get("prestador", ""),
            "CNPJ Tomador": nota.get("cnpj_tomador", ""),
            "Nome Tomador": nota.get("tomador", ""),
            "Descricao do Servico": nota.get("discriminacao", ""),
            "Valor Total da Nota": nota.get("_valor_total_float"),
            "PIS Retido": nota.get("_pis_float"),
            "COFINS Retido": nota.get("_cofins_float"),
            "CSLL Retido": nota.get("_csll_float"),
            "INSS Retido": nota.get("_inss_float"),
            "IRRF Retido": nota.get("_irrf_float"),
            "ISS Retido": nota.get("_iss_float"),
            "Total Retido": nota.get("_total_retencoes_float"),
            "Valor Liquido (pos retencao)": nota.get("_valor_liquido_float"),
            "Tributos Retidos": nota.get("retencoes_encontradas", ""),
            "Situacao do ISS": nota.get("obs_iss", ""),
            "Avisos": nota.get("obs_geral", ""),
        })
    return linhas


def listar_fontes_xml(pasta):
    """
    Varre a pasta informada (incluindo subpastas) e devolve a lista de
    "fontes" de XML encontradas -- tanto arquivos .xml soltos quanto
    XMLs que estao DENTRO de arquivos .zip (sem precisar extrair
    manualmente antes).

    Cada item da lista e:
        - uma string, para um .xml solto (o caminho completo dele)
        - uma tupla ("zip", caminho_do_zip, nome_interno), para um .xml
          que esta dentro de um .zip (nome_interno e o caminho dele
          DENTRO do zip, ex.: "notas/3016.xml")
    """
    fontes_encontradas = []
    # A varredura parte do caminho ja com o prefixo de caminho longo (ver
    # _caminho_longo_windows) -- sem isso, o os.walk PULA EM SILENCIO as
    # subpastas que passam de 260 caracteres, e os XMLs delas nem
    # chegariam a ser lidos.
    for pasta_atual, _subpastas, arquivos in os.walk(_caminho_longo_windows(pasta)):
        for nome_arquivo in arquivos:
            caminho_completo = os.path.join(pasta_atual, nome_arquivo)
            if nome_arquivo.lower().endswith(".xml"):
                fontes_encontradas.append(caminho_completo)
            elif nome_arquivo.lower().endswith(".pdf") and MOTOR_RETENCOES_OK:
                # PDF so interessa como NFS-e (nota de servico). Quem
                # decide se e mesmo uma NFS-e e o motor de retencoes,
                # ao tentar ler o layout.
                fontes_encontradas.append(("pdf", caminho_completo))
            elif nome_arquivo.lower().endswith(".zip"):
                try:
                    with zipfile.ZipFile(caminho_completo) as arquivo_zip:
                        for nome_interno in arquivo_zip.namelist():
                            if nome_interno.lower().endswith(".xml"):
                                fontes_encontradas.append(("zip", caminho_completo, nome_interno))
                except (zipfile.BadZipFile, OSError):
                    pass  # zip corrompido/invalido/ilegivel -- ignora, sem travar o resto do processamento
    return fontes_encontradas


# Verde da logo da HEC Assessoria Contabil -- mesma cor de marca usada
# na interface do programa (ver VERDE_HEC mais abaixo), aplicada aqui
# no cabecalho das planilhas geradas para manter a identidade visual.
VERDE_HEC_EXCEL = "00926E"


def formatar_planilha_hec(planilha, df):
    """
    Aplica a formatacao padrao HEC numa aba ja escrita pelo
    pandas/openpyxl: cabecalho verde (cor da logo) com texto branco em
    negrito, linha de cabecalho congelada (fica visivel ao rolar) e
    largura de coluna ajustada ao conteudo.
    """
    preenchimento_cabecalho = PatternFill(start_color=VERDE_HEC_EXCEL, end_color=VERDE_HEC_EXCEL, fill_type="solid")
    fonte_cabecalho = Font(color="000000", bold=True)
    alinhamento_cabecalho = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for indice_coluna, nome_coluna in enumerate(df.columns, start=1):
        celula = planilha.cell(row=1, column=indice_coluna)
        celula.fill = preenchimento_cabecalho
        celula.font = fonte_cabecalho
        celula.alignment = alinhamento_cabecalho

        maior_texto = max([len(str(nome_coluna))] + [len(str(valor)) for valor in df.iloc[:, indice_coluna - 1]])
        planilha.column_dimensions[get_column_letter(indice_coluna)].width = min(max(maior_texto + 2, 12), 45)

    # Colunas de dinheiro saem com separador de milhar e 2 casas
    # ("22.866,00" em vez de "22866"), e as de aliquota com 2 casas --
    # sem isso a conferencia da guia no Excel fica ilegivel.
    for indice_coluna, nome_coluna in enumerate(df.columns, start=1):
        nome = str(nome_coluna)
        if not pd.api.types.is_numeric_dtype(df.iloc[:, indice_coluna - 1]):
            continue
        if any(marca in nome for marca in ("Valor", "Retido", "Retida", "Base de Calculo",
                                           "CSRF", "IBS", "CBS", "Imposto Seletivo",
                                           "Total Retido", "vTotalRet", "Reembolso")):
            formato = '#,##0.00'
        elif "Aliquota" in nome or nome.strip().endswith("%"):
            formato = '0.00'
        else:
            continue
        letra = get_column_letter(indice_coluna)
        for numero_linha in range(2, len(df) + 2):
            planilha[f"{letra}{numero_linha}"].number_format = formato

    planilha.freeze_panes = "A2"
    planilha.row_dimensions[1].height = 28


def _remover_colunas_internas(df):
    """
    Tira do DataFrame as colunas de uso interno (as que comecam com "_",
    como _retencoes e _reforma): elas carregam os valores ja calculados
    para montar as abas consolidadas, e nao devem aparecer na planilha.
    """
    internas = [coluna for coluna in df.columns if str(coluna).startswith("_")]
    if internas:
        df.drop(columns=internas, inplace=True)
    return df


def _forcar_colunas_como_texto(df, colunas_texto):
    """Converte as colunas informadas (se existirem no df) para texto --
    evita que o Excel "coma" zeros a esquerda de codigos/chaves."""
    for coluna in colunas_texto:
        if coluna in df.columns:
            df[coluna] = df[coluna].astype(str)


def _escrever_aba_excel(writer, df, nome_aba, colunas_texto):
    """
    Escreve um DataFrame como uma aba do Excel ja com a formatacao HEC
    (ver formatar_planilha_hec) e com as 'colunas_texto' formatadas em
    celula-texto ("@"), para o Excel nao reinterpretar codigos/chaves
    como numero.
    """
    df.to_excel(writer, index=False, sheet_name=nome_aba)
    planilha = writer.sheets[nome_aba]
    for coluna in colunas_texto:
        if coluna not in df.columns:
            continue
        indice_coluna = df.columns.get_loc(coluna) + 1
        letra_coluna = planilha.cell(row=1, column=indice_coluna).column_letter
        for linha_num in range(2, len(df) + 2):
            celula = planilha[f"{letra_coluna}{linha_num}"]
            celula.number_format = "@"
    formatar_planilha_hec(planilha, df)


def gerar_planilha(pastas_origem, arquivo_saida, callback_log=print):
    """
    Funcao principal: varre a(s) pasta(s), processa cada XML -- reconhece
    NF-e, CT-e e NFS-e Nacional, cada um indo para a sua propria aba --
    e salva o resultado consolidado em Excel (.xlsx) ou CSV, dependendo
    da extensao informada em 'arquivo_saida'. Cada etapa e reportada
    via 'callback_log' (por padrao, print no console).

    'pastas_origem' aceita uma unica pasta (string) ou uma lista de
    pastas -- quando e uma lista, os XMLs de TODAS elas (e suas
    subpastas) entram no mesmo resultado consolidado.

    Devolve uma tupla (sucesso, mensagem):
        sucesso  -> True/False
        mensagem -> texto explicando o resultado final
    """
    if isinstance(pastas_origem, str):
        pastas_origem = [pastas_origem]

    fontes_xml = []
    for pasta in pastas_origem:
        callback_log(f"Procurando arquivos XML em: {pasta}")
        fontes_xml.extend(listar_fontes_xml(pasta))

    if not fontes_xml:
        mensagem = "Nenhum arquivo .xml (solto ou dentro de .zip) foi encontrado na(s) pasta(s) de origem selecionada(s)."
        callback_log(mensagem)
        return False, mensagem

    callback_log(f"{len(fontes_xml)} arquivo(s) XML encontrado(s). Processando...")

    linhas_nfe = []
    linhas_nfce = []
    linhas_cte = []
    linhas_nfse = []
    linhas_nfse_abrasf = []
    linhas_parcelas = []
    linhas_condicoes_pagamento = []
    linhas_itens = []
    linhas_nfse_pdf = []
    cancelamentos = {}
    chaves_ja_lidas = set()
    quantidade_repetidos = 0
    for fonte in fontes_xml:
        if isinstance(fonte, tuple) and fonte[0] == "pdf":
            callback_log(f"Lendo (PDF): {os.path.basename(fonte[1])}")
            linhas_nfse_pdf.extend(_processar_pdf_nfse(fonte[1], callback_log=callback_log))
            continue

        nome_para_log = f"{fonte[2]} (dentro de {os.path.basename(fonte[1])})" if isinstance(fonte, tuple) else os.path.basename(fonte)
        callback_log(f"Lendo: {nome_para_log}")
        tipo, dados, parcelas_da_nota, condicao_pagamento, itens_da_nota = processar_arquivo_xml(fonte, callback_log=callback_log)

        # Evento de cancelamento: nao e nota, e o aviso de que uma
        # nota (identificada pela chave) foi cancelada. Guarda para
        # cruzar com as notas depois que o lote inteiro for lido.
        if tipo == "evento_cancelamento":
            cancelamentos[dados["Chave da Nota Cancelada"]] = dados
            continue

        # Mesmo documento lido de novo (outra copia do XML) -- ignora
        # inteiro (inclusive itens/parcelas), senao os valores somam em
        # dobro na planilha.
        chave_unica = _chave_unica_documento(tipo, dados) if tipo else None
        if chave_unica is not None:
            if chave_unica in chaves_ja_lidas:
                quantidade_repetidos += 1
                continue
            chaves_ja_lidas.add(chave_unica)

        if tipo == "nfe":
            linhas_nfe.append(dados)
            linhas_parcelas.extend(parcelas_da_nota)
            linhas_itens.extend(itens_da_nota)
            if condicao_pagamento is not None:
                linhas_condicoes_pagamento.append(condicao_pagamento)
        elif tipo == "nfce":
            linhas_nfce.append(dados)
            linhas_parcelas.extend(parcelas_da_nota)
            linhas_itens.extend(itens_da_nota)
            if condicao_pagamento is not None:
                linhas_condicoes_pagamento.append(condicao_pagamento)
        elif tipo == "cte":
            linhas_cte.append(dados)
        elif tipo == "nfse":
            linhas_nfse.append(dados)
        elif tipo == "nfse_abrasf":
            linhas_nfse_abrasf.append(dados)

    # ---- Cancelamentos -------------------------------------------------
    # So da para marcar uma nota como cancelada DEPOIS de ler o lote
    # inteiro, porque o cancelamento vem num arquivo separado da nota.
    # A nota cancelada continua na planilha (com os valores que tinha),
    # so que marcada -- se sumisse, ninguem perceberia que ela existe.
    quantidade_canceladas = 0
    if cancelamentos:
        for linha in linhas_nfse:
            chave = (linha.get("Chave/Id da NFS-e") or "")
            chave = chave[3:] if chave.startswith("NFS") else chave
            evento = cancelamentos.get(chave)
            if evento is None:
                continue
            quantidade_canceladas += 1
            linha["Situacao"] = "CANCELADA"
            linha["Cancelamento"] = (f"Cancelada em {evento['Data do Cancelamento']}. "
                                     f"Motivo: {evento['Motivo']}")
        callback_log(f"{len(cancelamentos)} evento(s) de cancelamento encontrado(s); "
                     f"{quantidade_canceladas} nota(s) marcada(s) como CANCELADA.")
        if quantidade_canceladas < len(cancelamentos):
            callback_log("[AVISO] Ha evento(s) de cancelamento cuja NFS-e nao esta na(s) "
                         "pasta(s) analisada(s) -- essa(s) nota(s) pode(m) estar sendo "
                         "contada(s) como valida(s) em outro relatorio.")

    # Toda NFS-e Nacional recebe a coluna Situacao (as nao canceladas
    # ficam "Normal"), senao a coluna so apareceria em alguns lotes.
    for linha in linhas_nfse:
        linha.setdefault("Situacao", "Normal")
        linha.setdefault("Cancelamento", "")

    # ---- Abas consolidadas (retencoes e Reforma Tributaria) ------------
    # Montadas DEPOIS do cruzamento de cancelamentos, para que a aba de
    # retencoes ja saia com a nota marcada como CANCELADA.
    linhas_retencoes = montar_aba_retencoes(linhas_nfse, linhas_nfse_abrasf,
                                            linhas_nfse_pdf, linhas_nfe, linhas_nfce)
    linhas_reforma = montar_aba_reforma_tributaria(linhas_nfse, linhas_nfe, linhas_nfce)

    if not (linhas_nfe or linhas_nfce or linhas_cte or linhas_nfse
            or linhas_nfse_abrasf or linhas_nfse_pdf):
        mensagem = ("Nenhum documento valido (NF-e, NFC-e, CT-e, NFS-e em XML ou NFS-e em PDF) "
                    "foi extraido dos arquivos encontrados. Nada foi salvo.")
        callback_log(mensagem)
        return False, mensagem

    # ---- NF-e e NFC-e (Cupom Fiscal) ------------------------------------
    # Usam exatamente o mesmo layout de campos (ver identificar_tipo_documento
    # / _processar_nfe) -- so vao para abas diferentes.
    df_nfe = None
    df_nfce = None
    df_parcelas = None
    df_condicoes = None
    df_itens = None
    colunas_texto_nfe = ["Chave de Acesso (chNFe)", "CNPJ Emitente", "Numero da Nota (nNF)", "CFOP",
                          "CNPJ/CPF do Comprador", "Numero da Fatura (nFat)"]
    colunas_texto_parcelas = ["Chave de Acesso (chNFe)", "Numero da Nota (nNF)",
                               "Numero da Fatura (nFat)", "Numero da Parcela (nDup)"]
    colunas_texto_condicoes = ["Chave de Acesso (chNFe)", "Numero da Nota (nNF)", "Numero do Orcamento"]
    colunas_texto_itens = ["Chave de Acesso (chNFe)", "Numero da Nota (nNF)", "Item",
                            "Codigo do Produto (cProd)", "NCM", "CFOP"]

    if linhas_nfe:
        df_nfe = _remover_colunas_internas(pd.DataFrame(linhas_nfe))
        # IMPORTANTE: CNPJ, Chave de Acesso, Numero da Nota e CFOP sao
        # codigos, nao numeros -- ver _forcar_colunas_como_texto.
        _forcar_colunas_como_texto(df_nfe, colunas_texto_nfe)
        for coluna in ["Valor Total da Nota (vNF)", "ISS Retido (vISSRetencao)",
                       "PIS Retido (vRetPIS)", "COFINS Retido (vRetCOFINS)",
                       "CSLL Retido (vRetCSLL)", "IRRF Retido (vIRRF)",
                       "INSS Retido (vRetPrev)", "Base de Calculo do IRRF (vBCIRRF)",
                       "Base de Calculo do INSS (vBCRetPrev)", "Total Retido"]:
            if coluna in df_nfe.columns:
                df_nfe[coluna] = pd.to_numeric(df_nfe[coluna], errors="coerce")

    if linhas_nfce:
        df_nfce = _remover_colunas_internas(pd.DataFrame(linhas_nfce))
        _forcar_colunas_como_texto(df_nfce, colunas_texto_nfe)
        for coluna in ["Valor Total da Nota (vNF)", "ISS Retido (vISSRetencao)",
                       "PIS Retido (vRetPIS)", "COFINS Retido (vRetCOFINS)",
                       "CSLL Retido (vRetCSLL)", "IRRF Retido (vIRRF)",
                       "INSS Retido (vRetPrev)", "Total Retido"]:
            if coluna in df_nfce.columns:
                df_nfce[coluna] = pd.to_numeric(df_nfce[coluna], errors="coerce")

    # Aba separada "Fatura e Duplicatas" -- so existe se pelo menos uma
    # nota (NF-e ou NFC-e) do lote tiver o bloco cobr/dup (venda a
    # prazo). Uma linha por PARCELA (nao por nota), para facilitar
    # conferencia de vencimentos/valores no Excel (filtro, soma, etc.).
    if linhas_parcelas:
        df_parcelas = pd.DataFrame(linhas_parcelas)
        _forcar_colunas_como_texto(df_parcelas, colunas_texto_parcelas)
        df_parcelas["Valor da Parcela (vDup)"] = pd.to_numeric(df_parcelas["Valor da Parcela (vDup)"], errors="coerce")

    # Aba separada "Condicoes de Pagamento (Texto)" -- extracao
    # HEURISTICA do texto livre de infCpl (ver
    # extrair_condicoes_pagamento_do_texto). Mantem o texto original
    # ao lado, para conferencia manual.
    if linhas_condicoes_pagamento:
        df_condicoes = pd.DataFrame(linhas_condicoes_pagamento)
        _forcar_colunas_como_texto(df_condicoes, colunas_texto_condicoes)

    # Aba separada "Itens da Nota" -- uma linha por ITEM/produto das
    # NF-e/NFC-e do lote (ver extrair_itens_nfe). Quantidade e valores
    # ficam numericos para permitir soma/filtro direto no Excel.
    if linhas_itens:
        df_itens = pd.DataFrame(linhas_itens)
        _forcar_colunas_como_texto(df_itens, colunas_texto_itens)
        for coluna in ["Quantidade (qCom)", "Valor Unitario (vUnCom)", "Valor Total do Item (vProd)"]:
            df_itens[coluna] = pd.to_numeric(df_itens[coluna], errors="coerce")

    # ---- CT-e ----------------------------------------------------------
    df_cte = None
    colunas_texto_cte = ["Chave de Acesso (chCTe)", "Numero do CT-e (nCT)", "CFOP",
                          "CNPJ Transportadora (emit)", "CNPJ Remetente (rem)", "CNPJ Destinatario (dest)"]
    if linhas_cte:
        df_cte = pd.DataFrame(linhas_cte)
        _forcar_colunas_como_texto(df_cte, colunas_texto_cte)
        for coluna in ["Valor Total da Prestacao (vTPrest)", "Valor a Receber (vRec)"]:
            df_cte[coluna] = pd.to_numeric(df_cte[coluna], errors="coerce")

    # ---- NFS-e Nacional --------------------------------------------------
    df_nfse = None
    colunas_texto_nfse = ["Chave/Id da NFS-e", "Numero da NFS-e (nNFSe)",
                           "CNPJ Prestador (emit)", "CNPJ/CPF Tomador (toma)"]
    if linhas_nfse:
        df_nfse = _remover_colunas_internas(pd.DataFrame(linhas_nfse))
        _forcar_colunas_como_texto(df_nfse, colunas_texto_nfse)
        for coluna in ["Valor do Servico (vServ)", "Base de Calculo ISS (vBC)", "Aliquota ISS % (pAliqAplic)",
                       "Valor do ISS (vISSQN)", "Valor Liquido (vLiq)",
                       "Valor do ISS Retido", "PIS Retido", "COFINS Retido",
                       "CSLL Retido (vRetCSLL)", "IRRF Retido (vRetIRRF)",
                       "INSS Retido (vRetCP)", "Total Retido (calculado)",
                       "Total Retido Informado na Nota (vTotalRet)",
                       "PIS/COFINS da Operacao (nao retido)", "Total IBS + CBS + IS"]:
            if coluna in df_nfse.columns:
                df_nfse[coluna] = pd.to_numeric(df_nfse[coluna], errors="coerce")

    # ---- NFS-e Municipal (ABRASF / Nota Fiscal Paulistana) ----------------
    df_nfse_abrasf = None
    colunas_texto_nfse_abrasf = ["Numero da NFS-e", "Codigo de Verificacao", "CNPJ/CPF Prestador",
                                  "CNPJ/CPF Tomador", "Item da Lista de Servico", "Municipio"]
    if linhas_nfse_abrasf:
        df_nfse_abrasf = _remover_colunas_internas(pd.DataFrame(linhas_nfse_abrasf))
        _forcar_colunas_como_texto(df_nfse_abrasf, colunas_texto_nfse_abrasf)
        for coluna in ["Valor dos Servicos", "Base de Calculo ISS", "Aliquota ISS", "Valor do ISS",
                       "PIS Retido", "COFINS Retido", "CSLL Retido", "IR Retido", "INSS Retido",
                       "Valor do ISS Retido", "Total Retido", "Valor Liquido"]:
            if coluna in df_nfse_abrasf.columns:
                df_nfse_abrasf[coluna] = pd.to_numeric(df_nfse_abrasf[coluna], errors="coerce")

    # ---- NFS-e lidas de PDF (via motor de retencoes) ---------------------
    df_nfse_pdf = None
    colunas_texto_nfse_pdf = ["Numero da Nota", "CNPJ Prestador", "CNPJ Tomador", "Pagina(s)"]
    if linhas_nfse_pdf:
        df_nfse_pdf = pd.DataFrame(linhas_nfse_pdf)
        _forcar_colunas_como_texto(df_nfse_pdf, colunas_texto_nfse_pdf)
        for coluna in ["Valor Total da Nota", "PIS Retido", "COFINS Retido", "CSLL Retido",
                       "INSS Retido", "IRRF Retido", "ISS Retido", "Total Retido",
                       "Valor Liquido (pos retencao)"]:
            df_nfse_pdf[coluna] = pd.to_numeric(df_nfse_pdf[coluna], errors="coerce")

    # ---- Aba "Retencoes (ISS e Federais)" --------------------------------
    # A aba que o escritorio usa para fechar as guias do mes. Vem
    # ordenada por data e, dentro do dia, pelo maior valor retido.
    df_retencoes = None
    colunas_texto_retencoes = ["Numero do Documento", "CNPJ Prestador/Emitente",
                                "CNPJ/CPF Tomador/Destinatario"]
    if linhas_retencoes:
        df_retencoes = pd.DataFrame(linhas_retencoes, columns=COLUNAS_ABA_RETENCOES)
        _forcar_colunas_como_texto(df_retencoes, colunas_texto_retencoes)
        for coluna in ["Valor do Documento", "ISS Retido", "PIS Retido", "COFINS Retido",
                       "CSLL Retido", "IRRF Retido", "INSS Retido",
                       "CSRF (PIS+COFINS+CSLL)", "Total Retido",
                       "Valor Liquido a Pagar (calculado)", "Valor Liquido Informado na Nota"]:
            df_retencoes[coluna] = pd.to_numeric(df_retencoes[coluna], errors="coerce")
        df_retencoes.sort_values(by=["Total Retido"], ascending=False, inplace=True)

    # ---- Aba "Reforma Tributaria (IBS-CBS-IS)" ---------------------------
    df_reforma = None
    colunas_texto_reforma = ["Numero do Documento", "CNPJ Emitente/Prestador",
                              "CNPJ/CPF Destinatario/Tomador",
                              "CST IBS/CBS", "Classificacao Tributaria (cClassTrib)",
                              "Indicador de Operacao (cIndOp)", "Finalidade (finNFSe)",
                              "Destinatario (indDest)", "Consumidor Final (indFinal)"]
    if linhas_reforma:
        df_reforma = _remover_colunas_internas(
            pd.DataFrame(linhas_reforma, columns=COLUNAS_ABA_REFORMA))
        _forcar_colunas_como_texto(df_reforma, colunas_texto_reforma)
        for coluna in ["Valor do Documento", "Base de Calculo IBS/CBS",
                       "Valor IBS Estadual", "Valor IBS Municipal", "Valor IBS Total",
                       "Valor CBS", "Imposto Seletivo (vIS)", "Total IBS + CBS + IS",
                       "Credito Presumido IBS", "Credito Presumido CBS",
                       "IBS/CBS Diferido (vDif)", "Devolucao de Tributo (vDevTrib)",
                       "Valor Total do Documento (vTotNF)",
                       "Base de Calculo do ICMS (vBC)",
                       "Reembolso/Repasse (vCalcReeRepRes)"]:
            if coluna in df_reforma.columns:
                df_reforma[coluna] = pd.to_numeric(df_reforma[coluna], errors="coerce")

    extensao = os.path.splitext(arquivo_saida)[1].lower()

    # Cada aba que existir vira um arquivo -- a primeira da lista usa o
    # nome exato escolhido pelo usuario; as demais ganham um sufixo.
    abas_presentes = [
        ("NFe", df_nfe, colunas_texto_nfe, ""),
        ("NFC-e (Cupom Fiscal)", df_nfce, colunas_texto_nfe, "_nfce"),
        ("CT-e", df_cte, colunas_texto_cte, "_cte"),
        ("NFS-e Nacional", df_nfse, colunas_texto_nfse, "_nfse"),
        ("NFS-e Municipal (ABRASF)", df_nfse_abrasf, colunas_texto_nfse_abrasf, "_nfse_municipal"),
        ("NFS-e PDF (Retencoes)", df_nfse_pdf, colunas_texto_nfse_pdf, "_nfse_pdf"),
        ("Retencoes (ISS e Federais)", df_retencoes, colunas_texto_retencoes, "_retencoes"),
        ("Reforma Tributaria (IBS-CBS-IS)", df_reforma, colunas_texto_reforma, "_reforma_tributaria"),
        ("Itens da Nota", df_itens, colunas_texto_itens, "_itens"),
        ("Fatura e Duplicatas", df_parcelas, colunas_texto_parcelas, "_fatura_duplicatas"),
        ("Condicoes de Pagamento (Texto)", df_condicoes, colunas_texto_condicoes, "_condicoes_pagamento"),
    ]
    abas_presentes = [aba for aba in abas_presentes if aba[1] is not None]

    if extensao == ".csv":
        # CSV so suporta uma tabela por arquivo -- a primeira aba usa o
        # nome exato escolhido; as demais viram arquivos .csv ao lado.
        for indice, (_nome_aba, df_atual, _colunas, sufixo) in enumerate(abas_presentes):
            caminho = arquivo_saida if indice == 0 else os.path.splitext(arquivo_saida)[0] + sufixo + ".csv"
            df_atual.to_csv(caminho, index=False, sep=";", encoding="utf-8-sig")
    else:
        if extensao != ".xlsx":
            arquivo_saida = os.path.splitext(arquivo_saida)[0] + ".xlsx"

        # Gravamos usando o ExcelWriter para poder aplicar um FORMATO
        # DE CELULA "texto" (@) nas colunas de codigo, garantindo que
        # o Excel nao vai reinterpretar esses valores como numero.
        with pd.ExcelWriter(arquivo_saida, engine="openpyxl") as writer:
            for nome_aba, df_atual, colunas_texto_aba, _sufixo in abas_presentes:
                _escrever_aba_excel(writer, df_atual, nome_aba, colunas_texto_aba)

    partes_resumo = []
    if linhas_nfe:
        partes_resumo.append(f"{len(linhas_nfe)} NF-e")
    if linhas_nfce:
        partes_resumo.append(f"{len(linhas_nfce)} NFC-e (Cupom Fiscal)")
    if linhas_cte:
        partes_resumo.append(f"{len(linhas_cte)} CT-e")
    if linhas_nfse:
        partes_resumo.append(f"{len(linhas_nfse)} NFS-e Nacional")
    if linhas_nfse_abrasf:
        quantidade_paulistana = sum(1 for l in linhas_nfse_abrasf if l["Municipio"].startswith("SAO PAULO"))
        partes_resumo.append(f"{len(linhas_nfse_abrasf)} NFS-e Municipal ({quantidade_paulistana} Paulistana)")
    if linhas_nfse_pdf:
        com_retencao = sum(1 for l in linhas_nfse_pdf if l["Total Retido"])
        partes_resumo.append(f"{len(linhas_nfse_pdf)} NFS-e em PDF ({com_retencao} com retencao)")

    quantidade_com_parcelas = sum(1 for l in linhas_nfe + linhas_nfce if l["Quantidade de Parcelas"] > 0)
    mensagem = (
        f"Concluido! {', '.join(partes_resumo)} exportado(s) com sucesso"
        + (f", com {len(linhas_itens)} item(ns)/produto(s) detalhado(s) na aba 'Itens da Nota'" if linhas_itens else "")
        + (f", sendo {len(linhas_parcelas)} parcela(s) de fatura/duplicata em "
           f"{quantidade_com_parcelas} nota(s)." if linhas_parcelas else ".")
        + (f" {len(linhas_condicoes_pagamento)} nota(s) com condicao de pagamento reconhecida no texto de observacoes." if linhas_condicoes_pagamento else "")
        + (f" {quantidade_repetidos} arquivo(s) repetido(s) (mesmo documento em mais de um XML/.zip) foram ignorados "
           f"para nao contar em dobro." if quantidade_repetidos else "")
        + (f" ATENCAO: {quantidade_canceladas} nota(s) CANCELADA(S) -- estao marcadas na coluna "
           f"'Situacao' da aba NFS-e Nacional." if quantidade_canceladas else "")
        + (f"\n{len(linhas_retencoes)} nota(s) COM RETENCAO na fonte na aba "
           f"'Retencoes (ISS e Federais)' -- total retido de R$ "
           f"{sum(l['Total Retido'] for l in linhas_retencoes):,.2f}."
           if linhas_retencoes else "\nNenhuma nota do lote tem tributo retido na fonte.")
        + (f"\n{len(linhas_reforma)} nota(s) ja com IBS/CBS (Reforma Tributaria) na aba "
           f"'Reforma Tributaria (IBS-CBS-IS)'." if linhas_reforma else "")
        + f"\nArquivo salvo em: {os.path.abspath(arquivo_saida)}"
    )
    callback_log(mensagem)
    return True, mensagem


NOME_ARQUIVO_SAIDA = "resultado_final_XML.xlsx"


# Cinza classico do Windows 98 -- pedido do usuario para os botoes do
# programa terem o visual "retro" (cinza, em relevo/3D, fonte preta).
CINZA_WIN98 = "#C0C0C0"


def criar_botao_win98(parent, texto, comando):
    """
    Cria um botao no estilo classico do Windows 98: cinza, com relevo
    3D (borda clara/escura simulando luz vindo de cima-esquerda) e
    texto preto. O customtkinter (CTkButton) so desenha botoes "chapados"
    com cantos arredondados -- nao da pra fazer esse efeito de relevo
    com ele, entao aqui usamos o tk.Button classico (nao-temático), que
    e o unico que desenha esse bevel automaticamente via relief="raised".
    """
    return tk.Button(
        parent, text=texto, command=comando,
        bg=CINZA_WIN98, fg="#000000",
        activebackground=CINZA_WIN98, activeforeground="#000000",
        disabledforeground="#808080",
        font=(FONTE, 12, "bold"), relief="raised", bd=3,
        highlightthickness=0, cursor="hand2", padx=14, pady=6,
    )


# ====================================================================
# JANELA PRINCIPAL -- menu lateral fixo (225px) com logo/titulo/tema,
# + area de conteudo roladora a direita, organizada em "cards", igual
# ao padrao usado nos demais programas HEC.
# ====================================================================
class App(ctk.CTk):

    NOME_PROGRAMA_MENU = ("ANALISADOR DE", "NF-e")
    SUBTITULO_MENU = "Extracao de dados de\ndocumentos fiscais"

    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Light" if TEMA_ATUAL == "claro" else "Dark")
        ctk.set_default_color_theme("green")

        self.title(f"{' '.join(self.NOME_PROGRAMA_MENU)} {VERSAO_PROGRAMA} — HEC Assessoria Contabil")
        self.geometry("1200x800")
        self.minsize(980, 620)
        self.configure(fg_color=COR_FUNDO)

        try:
            self.iconbitmap(_caminho_recurso("logo_hec.ico"))
        except Exception:
            pass

        self.pastas_origem = []
        self.pasta_destino = ""
        self._processando = False

        self._build_menu()
        self._build_area_principal()

    # ---------------------------------------------------------------
    def _build_menu(self):
        m = ctk.CTkFrame(self, width=225, corner_radius=0, fg_color=COR_FUNDO_MENU)
        m.pack(side="left", fill="y")
        m.pack_propagate(False)

        if PIL_OK:
            try:
                im = Image.open(_caminho_recurso("logo.png"))
                ctk.CTkLabel(m, image=ctk.CTkImage(im, im, size=(120, 120)),
                             text="").pack(pady=(28, 10))
            except Exception:
                ctk.CTkLabel(m, text="HEC", font=ctk.CTkFont(FONTE, 42, "bold"),
                             text_color=VERDE_HEC).pack(pady=(40, 10))
        else:
            ctk.CTkLabel(m, text="HEC", font=ctk.CTkFont(FONTE, 42, "bold"),
                         text_color=VERDE_HEC).pack(pady=(40, 10))

        linha1, linha2 = self.NOME_PROGRAMA_MENU
        ctk.CTkLabel(m, text=linha1, font=ctk.CTkFont(FONTE, 18, "bold"),
                     text_color=COR_TEXTO).pack()
        ctk.CTkLabel(m, text=linha2, font=ctk.CTkFont(FONTE, 17, "bold"),
                     text_color=VERDE_HEC, wraplength=190, justify="center").pack(pady=(0, 4))
        ctk.CTkLabel(m, text=self.SUBTITULO_MENU,
                     font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
                     justify="center").pack(pady=(0, 20))

        ctk.CTkLabel(m, text=VERSAO_PROGRAMA, font=ctk.CTkFont(FONTE, 11),
                     text_color=CINZA_HEC).pack(side="bottom", pady=(0, 4))
        ctk.CTkLabel(m, text=NOME_ESCRITORIO, font=ctk.CTkFont(FONTE, 11),
                     text_color=CINZA_HEC, wraplength=190,
                     justify="center").pack(side="bottom", pady=(16, 4))

        self._var_tema_claro = ctk.BooleanVar(value=(TEMA_ATUAL == "claro"))
        ctk.CTkSwitch(
            m, text="Modo Claro", variable=self._var_tema_claro,
            onvalue=True, offvalue=False, command=self._alternar_tema,
            progress_color=VERDE_HEC, button_color="#FFFFFF", button_hover_color="#E8E8E8",
            text_color=COR_MUTED, font=ctk.CTkFont(FONTE, 11),
        ).pack(side="bottom", pady=(0, 10))

    def _alternar_tema(self):
        novo_tema = "claro" if self._var_tema_claro.get() else "escuro"
        salvar_tema_preferido(novo_tema)
        self._aplicar_tema_ao_vivo(novo_tema)

    def _aplicar_tema_ao_vivo(self, novo_tema):
        """Troca o tema SEM reiniciar o processo: reconstroi a tela do
        zero com as cores novas, preservando pastas ja selecionadas e
        o log atual."""
        estado_salvo = {
            "pastas_origem": list(self.pastas_origem),
            "pasta_destino": self.pasta_destino,
            "log": self._texto_log.get("1.0", "end-1c") if hasattr(self, "_texto_log") else "",
        }

        globals()["TEMA_ATUAL"] = novo_tema
        nova_paleta = _PALETA_CLARA if novo_tema == "claro" else _PALETA_ESCURA
        for nome_constante, valor in nova_paleta.items():
            globals()[nome_constante] = valor
        ctk.set_appearance_mode("Light" if novo_tema == "claro" else "Dark")

        for widget in self.winfo_children():
            widget.destroy()
        self.configure(fg_color=COR_FUNDO)
        self._build_menu()
        self._build_area_principal()

        self.pastas_origem = estado_salvo["pastas_origem"]
        self.pasta_destino = estado_salvo["pasta_destino"]
        self._atualizar_labels_pastas()
        if estado_salvo["log"]:
            self._texto_log.configure(state="normal")
            self._texto_log.insert("1.0", estado_salvo["log"])
            self._texto_log.configure(state="disabled")

    # ---------------------------------------------------------------
    def _build_area_principal(self):
        area = ctk.CTkScrollableFrame(self, fg_color=COR_FUNDO)
        area.pack(side="left", fill="both", expand=True, padx=22, pady=20)

        self._card_pasta_origem(area)
        self._card_pasta_destino(area)
        self._card_processar(area)

    def _card_pasta_origem(self, area):
        card = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                             border_width=1, corner_radius=10)
        card.pack(fill="x", pady=(0, 14))

        ctk.CTkLabel(card, text="1.  Pasta(s) de origem (onde estao os arquivos XML)",
                     font=ctk.CTkFont(FONTE, 16, "bold"),
                     text_color=COR_TEXTO).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(card, text="Pode adicionar mais de uma pasta -- os documentos de todas elas entram no "
                                 "mesmo resultado. Cada pasta pode conter subpastas -- o programa varre tudo "
                                 "recursivamente, inclusive XMLs dentro de arquivos .zip e NFS-e em PDF.",
                     font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
                     justify="left", wraplength=760).pack(anchor="w", padx=16, pady=(0, 10))

        linha_botoes = ctk.CTkFrame(card, fg_color="transparent")
        linha_botoes.pack(fill="x", padx=16, pady=(0, 8))

        criar_botao_win98(linha_botoes, "Adicionar Pasta de Origem...",
                          self._selecionar_pasta_origem).pack(side="left", padx=(0, 8))
        criar_botao_win98(linha_botoes, "Limpar Pastas",
                          self._limpar_pastas_origem).pack(side="left")

        self._label_pasta_origem = ctk.CTkLabel(
            card, text="Nenhuma pasta selecionada.",
            font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
            justify="left", wraplength=760, anchor="w",
        )
        self._label_pasta_origem.pack(anchor="w", padx=16, pady=(0, 16))

    def _card_pasta_destino(self, area):
        card = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                             border_width=1, corner_radius=10)
        card.pack(fill="x", pady=(0, 14))

        ctk.CTkLabel(card, text="2.  Pasta de destino (onde salvar a planilha)",
                     font=ctk.CTkFont(FONTE, 16, "bold"),
                     text_color=COR_TEXTO).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(card, text=f"O arquivo sera salvo como '{NOME_ARQUIVO_SAIDA}' na pasta escolhida.",
                     font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
                     justify="left", wraplength=760).pack(anchor="w", padx=16, pady=(0, 10))

        linha = ctk.CTkFrame(card, fg_color="transparent")
        linha.pack(fill="x", padx=16, pady=(0, 16))

        criar_botao_win98(linha, "Selecionar Pasta de Destino...",
                          self._selecionar_pasta_destino).pack(side="left", padx=(0, 12))

        self._label_pasta_destino = ctk.CTkLabel(
            linha, text="Nenhuma pasta selecionada.",
            font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
            justify="left", wraplength=560, anchor="w",
        )
        self._label_pasta_destino.pack(side="left", fill="x", expand=True)

    def _card_processar(self, area):
        card = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                             border_width=1, corner_radius=10)
        card.pack(fill="x", pady=(0, 14))

        ctk.CTkLabel(card, text="3.  Processar e gerar a planilha",
                     font=ctk.CTkFont(FONTE, 16, "bold"),
                     text_color=COR_TEXTO).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(card, text="Reconhece NF-e, NFC-e (Cupom Fiscal), CT-e, NFS-e Nacional e NFS-e Municipal "
                                 "(padrao ABRASF, incluindo a Nota Fiscal Paulistana), cada um numa aba propria da "
                                 "planilha. Documentos repetidos (o mesmo XML solto e dentro de .zip, por exemplo) "
                                 "sao contados uma vez so. Da NF-e/NFC-e extrai Chave de Acesso, Numero, Data de "
                                 "Emissao, CNPJ/Nome do Emitente, Nome e CNPJ/CPF do Comprador, Descricao dos "
                                 "Produtos, Valor Total, CFOP, os DOIS campos de Dados Adicionais (Informacoes "
                                 "Complementares e Informacoes ao Fisco), pais do comprador, Fatura/Duplicatas (quantidade de "
                                 "parcelas, vencimento e valor) e condicoes de pagamento descritas no texto das "
                                 "observacoes (orcamento, sinal, saldo, a vista) -- alem de uma aba 'Itens da Nota' "
                                 "com uma linha por produto (codigo, descricao, NCM, CFOP, quantidade e valores). "
                                 "Do CT-e extrai dados do transporte (transportadora, remetente, "
                                 "destinatario, valores, vencimento). Das NFS-e extrai prestador, tomador, municipio, "
                                 "descricao do servico, valores/ISS e retencoes federais. Le NFS-e tambem em PDF "
                                 "(layout antigo de prefeitura, DANFSe nacional e PDF escaneado via OCR), separando "
                                 "o que e retencao de verdade do que e tributo da propria operacao, e marca as notas "
                                 "CANCELADAS quando o evento de cancelamento estiver na pasta.",
                     font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
                     justify="left", wraplength=760).pack(anchor="w", padx=16, pady=(0, 10))

        linha_botoes = ctk.CTkFrame(card, fg_color="transparent")
        linha_botoes.pack(fill="x", padx=16, pady=(0, 12))

        self._botao_processar = criar_botao_win98(
            linha_botoes, "Gerar Planilha", self._iniciar_processamento)
        self._botao_processar.pack(side="left", padx=(0, 8))

        criar_botao_win98(linha_botoes, "Limpar Log", self._limpar_log).pack(side="left")

        self._texto_log = ctk.CTkTextbox(
            card, height=260, fg_color=COR_FUNDO, text_color=COR_TEXTO,
            font=ctk.CTkFont("Consolas", 12), border_width=1, border_color=COR_BORDA,
            wrap="word", state="disabled",
        )
        self._texto_log.pack(fill="x", padx=16, pady=(0, 16))

    # ---------------------------------------------------------------
    def _atualizar_labels_pastas(self):
        if self.pastas_origem:
            texto = f"{len(self.pastas_origem)} pasta(s) selecionada(s):\n" + "\n".join(
                f" - {pasta}" for pasta in self.pastas_origem)
        else:
            texto = "Nenhuma pasta selecionada."
        self._label_pasta_origem.configure(text=texto)
        self._label_pasta_destino.configure(
            text=self.pasta_destino if self.pasta_destino else "Nenhuma pasta selecionada.")

    def _selecionar_pasta_origem(self):
        pasta = filedialog.askdirectory(
            parent=self, title="Selecione uma PASTA DE ORIGEM (onde estao os arquivos XML)")
        if pasta and pasta not in self.pastas_origem:
            self.pastas_origem.append(pasta)
            self._atualizar_labels_pastas()

    def _limpar_pastas_origem(self):
        self.pastas_origem = []
        self._atualizar_labels_pastas()

    def _selecionar_pasta_destino(self):
        pasta = filedialog.askdirectory(
            parent=self, title="Selecione a PASTA DE DESTINO (onde a planilha sera salva)")
        if pasta:
            self.pasta_destino = pasta
            self._label_pasta_destino.configure(text=pasta)

    def _limpar_log(self):
        self._texto_log.configure(state="normal")
        self._texto_log.delete("1.0", "end")
        self._texto_log.configure(state="disabled")

    def _logar(self, mensagem):
        self._texto_log.configure(state="normal")
        self._texto_log.insert("end", mensagem + "\n")
        self._texto_log.see("end")
        self._texto_log.configure(state="disabled")

    # ---------------------------------------------------------------
    def _iniciar_processamento(self):
        if self._processando:
            return

        if not self.pastas_origem:
            messagebox.showwarning("Pasta de origem nao selecionada",
                                    "Adicione ao menos uma pasta de origem (onde estao os arquivos XML) antes de continuar.",
                                    parent=self)
            return
        if not self.pasta_destino:
            messagebox.showwarning("Pasta de destino nao selecionada",
                                    "Selecione a pasta de destino (onde a planilha sera salva) antes de continuar.",
                                    parent=self)
            return

        self._limpar_log()
        self._processando = True
        self._botao_processar.configure(state="disabled", text="Processando...")

        caminho_saida = os.path.join(self.pasta_destino, NOME_ARQUIVO_SAIDA)
        # Roda em uma thread separada para nao travar a janela enquanto
        # processa muitos arquivos XML.
        thread = threading.Thread(
            target=self._processar_em_segundo_plano,
            args=(list(self.pastas_origem), caminho_saida),
            daemon=True,
        )
        thread.start()

    def _processar_em_segundo_plano(self, pastas_origem, caminho_saida):
        def log_thread_safe(mensagem):
            self.after(0, self._logar, mensagem)

        try:
            sucesso, mensagem = gerar_planilha(pastas_origem, caminho_saida, callback_log=log_thread_safe)
        except Exception as erro:
            sucesso, mensagem = False, f"Erro inesperado ao processar: {erro}"
            log_thread_safe(mensagem)

        self.after(0, self._finalizar_processamento, sucesso, mensagem)

    def _finalizar_processamento(self, sucesso, mensagem):
        self._processando = False
        self._botao_processar.configure(state="normal", text="Gerar Planilha")
        if sucesso:
            messagebox.showinfo("Concluido", mensagem, parent=self)
        else:
            messagebox.showerror("Nao foi possivel concluir", mensagem, parent=self)


if __name__ == "__main__":
    app = App()
    app.mainloop()
