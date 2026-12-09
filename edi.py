"""Carregamento da planilha EDI e resolução/desempate de datas de canhotos."""

import logging
import os
import re
from collections.abc import Callable
from contextlib import closing
from datetime import date, datetime
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

logger = logging.getLogger(__name__)

# Caminho padrão relativo ao projeto; pode ser sobrescrito por EDI_CAMINHO no .env.
CAMINHO_EDI_PADRAO = str(Path(__file__).with_name('data') / '01 - BASE EDI.xlsx')
COLUNA_NF = 'Nº NF-e'
COLUNA_SERIE = 'Sér'
COLUNA_DATA = 'Dt. Confirm. Cliente'
FORMATOS_DATA_EDI = ('%d.%m.%Y', '%d/%m/%Y', '%Y-%m-%d')
FORMATO_DATA_CANHOTO = '%d/%m/%Y'
PADRAO_DATA_CANHOTO = re.compile(r'[0-9]{2}/[0-9]{2}/[0-9]{4}')
PADRAO_DATA_PARCIAL = re.compile(
    r'^(?P<dia>[0-9]{2})/(?P<mes>[0-9]{2}|\?\?)(?:/(?P<ano>[0-9]{4}|\?\?\?\?))?$'
)
PADRAO_IDENTIFICADOR = re.compile(r'[0-9]{1,32}')
MINIMO_CANDIDATAS = 1
MAXIMO_CANDIDATAS = 4
ERROS_LEITURA_EDI = (OSError, ValueError, BadZipFile, InvalidFileException, ParseError)

IndiceEdi = dict[tuple[int, int], set[date]]
PadraoData = tuple[int, int | None, int | None]


def _converter_data_edi(valor: object) -> date | None:
    """Converte a célula da base (texto ou data do Excel) em date; None se inválida."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor or '').strip()
    for formato in FORMATOS_DATA_EDI:
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def _inteiro_ou_none(valor: object) -> int | None:
    # A base grava a NF com zeros à esquerda ('000106383'); comparar como inteiro evita falso negativo.
    texto = str(valor if valor is not None else '').strip()
    return int(texto) if PADRAO_IDENTIFICADOR.fullmatch(texto) else None


def carregar_indice_edi(caminho: Path | None = None) -> IndiceEdi:
    """Reúne as datas de todas as abas válidas por (NF, série)."""
    if caminho is None:
        caminho_env = os.getenv('EDI_CAMINHO', '').strip().strip('"').strip("'")
        caminho = Path(caminho_env) if caminho_env else Path(CAMINHO_EDI_PADRAO)

    indice: IndiceEdi = {}
    try:
        # read_only evita carregar todas as linhas do Excel de uma vez.
        livro_aberto = load_workbook(caminho, read_only=True, data_only=True)
        with closing(livro_aberto) as livro:
            for aba in livro.worksheets:
                linhas = aba.iter_rows(values_only=True)
                cabecalho = next(linhas, None) or ()
                # Tolera espaços sobrando nos nomes das colunas.
                cabecalho = tuple(str(c).strip() if c is not None else '' for c in cabecalho)
                try:
                    pos_nf, pos_serie, pos_data = (
                        cabecalho.index(coluna)
                        for coluna in (COLUNA_NF, COLUNA_SERIE, COLUNA_DATA)
                    )
                except ValueError:
                    logger.warning(
                        'Aba %r da base EDI sem as colunas esperadas; aba ignorada.',
                        aba.title,
                    )
                    continue

                ultima_posicao = max(pos_nf, pos_serie, pos_data)
                for linha in linhas:
                    if len(linha) <= ultima_posicao:
                        continue
                    nf = _inteiro_ou_none(linha[pos_nf])
                    serie = _inteiro_ou_none(linha[pos_serie])
                    data = _converter_data_edi(linha[pos_data])
                    if nf is not None and serie is not None and data is not None:
                        # Repetição idêntica entre abas não torna a consulta ambígua.
                        indice.setdefault((nf, serie), set()).add(data)
    except ERROS_LEITURA_EDI as erro:
        logger.warning(
            'Base EDI indisponível (%s); canhotos duvidosos seguem para validação.',
            type(erro).__name__,
        )
        return {}

    return indice


def _ler_data_canhoto(valor: object) -> date | None:
    if not isinstance(valor, str) or not PADRAO_DATA_CANHOTO.fullmatch(valor):
        return None
    try:
        return datetime.strptime(valor, FORMATO_DATA_CANHOTO).date()
    except ValueError:
        return None


def _parsear_padrao_data(valor: object) -> PadraoData | None:
    """Extrai (dia, mes_ou_None, ano_ou_None) de data completa ou parcial válida."""
    if not isinstance(valor, str):
        return None
    match = PADRAO_DATA_PARCIAL.fullmatch(valor.strip())
    if not match:
        return None

    dia = int(match.group('dia'))
    mes_str = match.group('mes')
    ano_str = match.group('ano')

    mes = None if mes_str == '??' else int(mes_str)
    ano = None if ano_str in (None, '????') else int(ano_str)

    if not (1 <= dia <= 31):
        return None
    if mes is not None and not (1 <= mes <= 12):
        return None

    # Valida combinação no calendário quando possível (usa ano bissexto 2024 se ano ausente).
    if mes is not None:
        try:
            date(ano if ano is not None else 2024, mes, dia)
        except ValueError:
            return None

    return (dia, mes, ano)


def _padrao_combina(data_edi: date, padrao: PadraoData) -> bool:
    dia, mes, ano = padrao
    if data_edi.day != dia:
        return False
    if mes is not None and data_edi.month != mes:
        return False
    if ano is not None and data_edi.year != ano:
        return False
    return True


def _extrair_padroes_candidatas(valores: object) -> set[PadraoData]:
    if not isinstance(valores, list) or not (
        MINIMO_CANDIDATAS <= len(valores) <= MAXIMO_CANDIDATAS
    ):
        return set()

    padroes: set[PadraoData] = set()
    for valor in valores:
        padrao = _parsear_padrao_data(valor)
        if padrao is None:
            return set()
        padroes.add(padrao)

    return padroes if len(padroes) == len(valores) else set()


def resolver_data_com_edi(
    registro: dict[str, object],
    indice: IndiceEdi | Callable[[], IndiceEdi],
) -> tuple[dict[str, object], bool]:
    """Desempata dia/mês/ano ou completa data parcial por NF e série usando o EDI."""
    resultado = registro.copy()
    valores = resultado.pop('candidatas', None)
    if 'data' not in resultado:
        return resultado, False

    data = resultado['data']
    # Se o agente reconheceu uma data completa válida ou confirmou em branco, mantém como está.
    if data == '' or _ler_data_canhoto(data) is not None:
        return resultado, False

    resultado['data'] = None

    # Regra A: data parcial (dia legível, mês e/ou ano ausentes ou ilegíveis).
    if data is not None:
        padrao_parcial = _parsear_padrao_data(data)
        padroes = {padrao_parcial} if padrao_parcial is not None else set()
    # Regra B: lista de candidatas (dúvida em dia, mês e/ou ano).
    else:
        padroes = _extrair_padroes_candidatas(valores)

    nf = _inteiro_ou_none(resultado.get('numero_nf'))
    serie = _inteiro_ou_none(resultado.get('serie'))
    if not padroes or nf is None or serie is None:
        return resultado, False

    base = indice() if callable(indice) else indice
    datas_edi = base.get((nf, serie), set())
    compativeis = {
        data_edi
        for data_edi in datas_edi
        if any(_padrao_combina(data_edi, padrao) for padrao in padroes)
    }

    if len(compativeis) == 1:
        resultado['data'] = next(iter(compativeis)).strftime(FORMATO_DATA_CANHOTO)
    return resultado, True
