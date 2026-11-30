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

# dd/mm/aaaa, dd/mm/aa ou dd/mm; mes e ano podem vir como '??' ('????' no ano).
# 'dd/xx' com xx > 12 (ex.: '08/25') e lido como dia/ano abreviado (ver _compativel).
PADRAO_PARCIAL = re.compile(r'(\d{2})/(\d{2}|\?\?)(?:/(\d{4}|\d{2}|\?\?\?\?|\?\?))?')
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
    """Reúne as datas de todas as abas válidas por (NF, série)."""
    caminho = caminho or Path(os.getenv('EDI_CAMINHO', CAMINHO_EDI_PADRAO))
    indice: IndiceEdi = {}
    try:
        # read_only evita carregar todas as linhas do Excel de uma vez.
        livro = load_workbook(caminho, read_only=True, data_only=True)
    except (OSError, ValueError) as erro:
        logger.warning(
            'Base EDI indisponível (%s); canhotos duvidosos seguem para validação.',
            type(erro).__name__,
        )
        return indice

    try:
        for aba in livro.worksheets:
            linhas = aba.iter_rows(values_only=True)
            cabecalho = next(linhas, None) or ()
            # Tolera espacos sobrando nos nomes das colunas.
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
    finally:
        livro.close()
    return indice


def data_e_parcial(data: object) -> bool:
    """True se a data e um texto legivel (dd/mm, dd/mm/aa, dd/??/aaaa...) mas nao completa."""
    if not isinstance(data, str):
        return False
    data = data.strip()
    if PADRAO_COMPLETA.fullmatch(data):
        return False
    return bool(PADRAO_PARCIAL.fullmatch(data))


def _compativel(parcial: str, candidata: date) -> bool:
    correspondencia = PADRAO_PARCIAL.fullmatch(str(parcial).strip())
    if not correspondencia:
        return True  # ilegivel: nao filtra
    dia, mes, ano = correspondencia.groups()
    if int(dia) != candidata.day:
        return False

    # 'dd/aa' (ex.: '08/25'): o segundo grupo e na verdade o ano abreviado.
    if ano is None and mes != DESCONHECIDO and int(mes) > 12:
        ano, mes = mes, None

    if mes not in (None, DESCONHECIDO) and 1 <= int(mes) <= 12 and int(mes) != candidata.month:
        return False
    if ano not in (None, '????', DESCONHECIDO):
        valor = int(ano)
        valor = valor + 2000 if valor < 100 else valor
        if valor != candidata.year:
            return False
    return True


def _filtrar_candidatas(parcial: str, datas_edi: set[date]) -> list[date]:
    return sorted(d for d in datas_edi if _compativel(parcial, d))


def resolver_data_com_edi(registro: dict, indice: IndiceEdi) -> tuple[dict, bool]:
    """Completa a data pela base EDI. Retorna (registro, consultou_edi).

    Regras:
    - data completa: nao consulta a base;
    - lista 'candidatas': interseccao com as datas da base para NF + serie;
    - data parcial: filtra as datas da base por dia/mes/ano conhecidos;
    - data vazia, None ou ilegivel: a base e a unica fonte;
    - so resolve quando sobra exatamente uma data; senao a data vira None
      (A Validar), pois uma data parcial nao e valida para o contrato de classificar().
    """
    data = registro.get('data')
    candidatas = registro.get('candidatas') or []
    # Remove a chave auxiliar para nao quebrar a validacao estrita de classificar().
    base = {chave: valor for chave, valor in registro.items() if chave != 'candidatas'}

    # Data completa e legivel: nao precisa da base.
    if not candidatas and isinstance(data, str) and PADRAO_COMPLETA.fullmatch(data.strip()):
        return base, False

    nf, serie = _inteiro_ou_none(base.get('numero_nf')), _inteiro_ou_none(base.get('serie'))
    datas_edi = indice.get((nf, serie), set()) if nf is not None and serie is not None else set()

    if candidatas:
        validas = {c for c in map(_converter_data_edi, candidatas) if c}
        compativeis = sorted(validas & datas_edi)
    elif data_e_parcial(data):
        compativeis = _filtrar_candidatas(data, datas_edi)
    else:
        # Vazia, None ou ilegivel: resolve se a base tiver uma unica data para a nota.
        compativeis = sorted(datas_edi)

    base['data'] = compativeis[0].strftime('%d/%m/%Y') if len(compativeis) == 1 else None
    return base, True