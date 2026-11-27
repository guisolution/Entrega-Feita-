import logging
import os
import re
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

logger = logging.getLogger(__name__)

# Caminho padrao informado pelo time; pode ser trocado pela variavel EDI_CAMINHO no .env.
CAMINHO_EDI_PADRAO = r'C:\Users\guilherme.inocencio\Downloads\canhotos_web\01 - Base EDI\01 - BASE EDI.xlsx'
COLUNA_NF = 'Nº NF-e'
COLUNA_SERIE = 'Sér'
COLUNA_DATA = 'Dt. Confirm. Cliente'
FORMATOS_DATA_EDI = ('%d.%m.%Y', '%d/%m/%Y', '%Y-%m-%d')
DESCONHECIDO = '??'

# dd/mm/aaaa onde mes e/ou ano podem vir como '??'/'????'; dd/mm (sem ano) tambem e aceito.
# O dia e obrigatorio: sem dia o canhoto nao e consultado na base.
PADRAO_PARCIAL = re.compile(r'(\d{2})/(\d{2}|\?\?)(?:/(\d{4}|\?\?\?\?))?')
PADRAO_COMPLETA = re.compile(r'\d{2}/\d{2}/\d{4}')

IndiceEdi = dict[tuple[int, int], set[date]]


def _converter_data_edi(valor: object) -> date | None:
    """Converte a celula da base (texto ou data do Excel) em date; None se invalida."""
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
    # A base grava a NF com zeros a esquerda ('000106383'); comparar como inteiro evita falso negativo.
    texto = str(valor or '').strip()
    return int(texto) if texto.isdigit() else None


def carregar_indice_edi(caminho: Path | None = None) -> IndiceEdi:
    """Le a base EDI e devolve {(nf, serie): {datas}}. Retorna vazio se a base nao estiver acessivel."""
    caminho = caminho or Path(os.getenv('EDI_CAMINHO', CAMINHO_EDI_PADRAO))
    indice: IndiceEdi = {}
    try:
        # read_only evita carregar a planilha inteira em memoria; a base nunca e alterada.
        livro = load_workbook(caminho, read_only=True, data_only=True)
    except (OSError, ValueError) as erro:
        logger.warning('Base EDI indisponivel (%s); canhotos duvidosos seguem para validacao.', type(erro).__name__)
        return indice
    try:
        linhas = livro.worksheets[0].iter_rows(values_only=True)
        cabecalho = next(linhas, None) or ()
        try:
            pos_nf, pos_serie, pos_data = (cabecalho.index(c) for c in (COLUNA_NF, COLUNA_SERIE, COLUNA_DATA))
        except ValueError:
            logger.warning('Base EDI sem as colunas esperadas; consulta ignorada.')
            return indice
        for linha in linhas:
            nf, serie = _inteiro_ou_none(linha[pos_nf]), _inteiro_ou_none(linha[pos_serie])
            data = _converter_data_edi(linha[pos_data])
            if nf is not None and serie is not None and data is not None:
                indice.setdefault((nf, serie), set()).add(data)
    finally:
        livro.close()
    return indice


def data_e_parcial(data: object) -> bool:
    """True se a data tem dia legivel mas falta mes e/ou ano (unico caso que consulta a base)."""
    if not isinstance(data, str) or PADRAO_COMPLETA.fullmatch(data):
        return False
    correspondencia = PADRAO_PARCIAL.fullmatch(data)
    return bool(correspondencia) and (
        correspondencia.group(2) == DESCONHECIDO
        or correspondencia.group(3) in (None, '????')
    )


def _compativel(parcial: str, candidata: date) -> bool:
    dia, mes, ano = PADRAO_PARCIAL.fullmatch(parcial).groups()
    if int(dia) != candidata.day:
        return False
    if mes not in (None, DESCONHECIDO) and int(mes) != candidata.month:
        return False
    return ano in (None, '????') or int(ano) == candidata.year


def _filtrar_candidatas(parcial: str, datas_edi: set[date]) -> list[date]:
    return sorted(d for d in datas_edi if _compativel(parcial, d))


def resolver_data_com_edi(registro: dict, indice: IndiceEdi) -> tuple[dict, bool]:
    """Completa mes/ano pela base EDI. Retorna (registro, consultou_edi).

    Regras:
    - data completa ou texto sem dia legivel: nao consulta a base;
    - data vazia/None, data parcial ou lista 'candidatas': consulta por NF + serie;
    - data vazia/None usa a base como fallback: resolve se a NF + serie tem uma unica data;
    - so resolve quando sobra exatamente uma data compativel; senao a data vira None
      (A Validar), pois uma data parcial nao e valida para o contrato de classificar().
    """
    data = registro.get('data')
    candidatas = registro.get('candidatas') or []
    # Remove a chave auxiliar para nao quebrar a validacao estrita de classificar().
    base = {chave: valor for chave, valor in registro.items() if chave != 'candidatas'}
    sem_data = not data
    if not sem_data and not data_e_parcial(data) and not candidatas:
        # Texto sem dia legivel nao vai a base: vira A Validar.
        if isinstance(data, str) and data and not PADRAO_COMPLETA.fullmatch(data):
            base['data'] = None
        return base, False

    nf, serie = _inteiro_ou_none(base.get('numero_nf')), _inteiro_ou_none(base.get('serie'))
    datas_edi = indice.get((nf, serie), set()) if nf is not None and serie is not None else set()

    if candidatas:
        validas = {c for c in map(_converter_data_edi, candidatas) if c}
        compativeis = sorted(validas & datas_edi)
    elif sem_data:
        compativeis = sorted(datas_edi)
    else:
        compativeis = _filtrar_candidatas(data, datas_edi)

    base['data'] = compativeis[0].strftime('%d/%m/%Y') if len(compativeis) == 1 else None
    return base, True