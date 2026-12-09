"""Testes unitários de resolução e desempate de datas via base EDI."""

from datetime import date
from pathlib import Path
from unittest.mock import Mock

import pytest
from openpyxl import Workbook

from canhotos import classificar
from edi import carregar_indice_edi, resolver_data_com_edi

NF_SERIE = (999999, 3)
DIA_14 = date(2026, 8, 14)
DIA_19 = date(2026, 8, 19)
DIA_29 = date(2026, 8, 29)


@pytest.fixture
def registro() -> dict[str, object]:
    """Representa uma dúvida entre duas leituras visuais do dia."""
    return {
        'numero_nf': '000999999',
        'serie': '3',
        'data': None,
        'assinado': True,
        'candidatas': ['19/08/2026', '14/08/2026'],
    }


@pytest.mark.parametrize(
    ('datas_edi', 'data_esperada'),
    [
        ({DIA_14}, '14/08/2026'),
        ({DIA_19}, '19/08/2026'),
        ({DIA_14, DIA_29}, '14/08/2026'),
        ({DIA_14, DIA_19}, None),
        ({DIA_29}, None),
        (set(), None),
    ],
)
def test_seleciona_apenas_correspondencia_unica(
    registro: dict[str, object], datas_edi: set[date], data_esperada: str | None,
) -> None:
    carregar = Mock(return_value={NF_SERIE: datas_edi})

    resultado, consultou = resolver_data_com_edi(registro, carregar)

    carregar.assert_called_once_with()
    assert consultou is True
    assert resultado['data'] == data_esperada
    assert resultado['numero_nf'] == '000999999'
    assert 'candidatas' not in resultado
    assert 'candidatas' in registro and registro['data'] is None
    assert classificar(resultado) == (0 if data_esperada else 1)


@pytest.mark.parametrize(
    ('data_lida', 'data_esperada', 'grupo'),
    [
        ('19/08/2026', '19/08/2026', 0),
        ('', '', 2),
        (None, None, 1),
        ('??/08/2026', None, 1),
        ('31/02/2026', None, 1),
        ('texto inválido', None, 1),
    ],
)
def test_nao_consulta_sem_padrao_parcial_ou_candidatas_validas(
    registro: dict[str, object],
    data_lida: str | None,
    data_esperada: str | None,
    grupo: int,
) -> None:
    registro.pop('candidatas')
    registro['data'] = data_lida
    carregar = Mock(return_value={NF_SERIE: {DIA_14}})

    resultado, consultou = resolver_data_com_edi(registro, carregar)

    carregar.assert_not_called()
    assert consultou is False
    assert resultado['data'] == data_esperada
    assert classificar(resultado) == grupo


@pytest.mark.parametrize('data_parcial', ['19/08', '19/??', '19/??/2026', '19/08/????'])
def test_consulta_edi_para_data_parcial_com_dia_legivel(
    registro: dict[str, object], data_parcial: str,
) -> None:
    registro.pop('candidatas')
    registro['data'] = data_parcial

    carregar_ok = Mock(return_value={NF_SERIE: {DIA_19}})
    resolvido, consultou = resolver_data_com_edi(registro, carregar_ok)
    carregar_ok.assert_called_once_with()
    assert consultou is True
    assert resolvido['data'] == '19/08/2026'
    assert classificar(resolvido) == 0

    carregar_sem_match = Mock(return_value={NF_SERIE: {DIA_14}})
    nao_resolvido, consultou_2 = resolver_data_com_edi(registro, carregar_sem_match)
    carregar_sem_match.assert_called_once_with()
    assert consultou_2 is True
    assert nao_resolvido['data'] is None
    assert classificar(nao_resolvido) == 1


@pytest.mark.parametrize(
    'candidatas',
    [
        [],
        ['14/08/2026', '14/08/2026'],
        ['14/08/2026', '31/08/2026', '32/08/2026'],
        ['14/08/2026', '2026-08-19'],
        ['14/08/2026', None],
        ['14/08/2026', '15/08/2026', '16/08/2026', '17/08/2026', '19/08/2026'],
        '14/08/2026',
        {'leitura': '14/08/2026'},
    ],
)
def test_rejeita_lista_de_candidatas_fora_do_contrato(
    registro: dict[str, object], candidatas: object,
) -> None:
    registro['candidatas'] = candidatas
    carregar = Mock(return_value={NF_SERIE: {DIA_14}})

    resultado, consultou = resolver_data_com_edi(registro, carregar)

    carregar.assert_not_called()
    assert consultou is False
    assert resultado['data'] is None


@pytest.mark.parametrize(
    'candidatas',
    [
        ['14/08/2026'],
        ['14/08/2026', '19/09/2026'],
        ['14/08/2026', '19/08/2025'],
    ],
)
def test_aceita_candidatas_validas_com_uma_opcao_ou_mes_ano_distintos(
    registro: dict[str, object], candidatas: list[str],
) -> None:
    registro['candidatas'] = candidatas
    carregar = Mock(return_value={NF_SERIE: {DIA_14}})

    resultado, consultou = resolver_data_com_edi(registro, carregar)

    carregar.assert_called_once_with()
    assert consultou is True
    assert resultado['data'] == '14/08/2026'


@pytest.mark.parametrize(
    ('campo', 'valor'),
    [
        ('numero_nf', None),
        ('serie', None),
        ('numero_nf', '²'),
        ('serie', '<3>'),
    ],
)
def test_nao_consulta_quando_nf_ou_serie_nao_e_valida(
    registro: dict[str, object], campo: str, valor: str | None,
) -> None:
    registro[campo] = valor
    carregar = Mock()

    resultado, consultou = resolver_data_com_edi(registro, carregar)

    carregar.assert_not_called()
    assert consultou is False
    assert resultado['data'] is None


@pytest.mark.parametrize('data_lida', ['', '19/08/2026'])
def test_preserva_data_lida_mesmo_se_houver_candidatas_indevidas(
    registro: dict[str, object], data_lida: str,
) -> None:
    registro['data'] = data_lida
    carregar = Mock()

    resultado, consultou = resolver_data_com_edi(registro, carregar)

    carregar.assert_not_called()
    assert consultou is False
    assert resultado['data'] == data_lida
    assert 'candidatas' not in resultado


def test_consulta_apenas_nf_e_serie_do_proprio_canhoto(
    registro: dict[str, object],
) -> None:
    indice = {(999999, 2): {DIA_14}, (999998, 3): {DIA_19}}

    resultado, consultou = resolver_data_com_edi(registro, indice)

    assert consultou is True
    assert resultado['data'] is None


def test_resolve_com_planilha_edi_e_ignora_linhas_duplicadas(
    registro: dict[str, object], tmp_path: Path,
) -> None:
    caminho = tmp_path / 'edi.xlsx'
    livro = Workbook()
    aba = livro.active
    aba.append(['Nº NF-e', 'Sér', 'Dt. Confirm. Cliente'])
    aba.append([999999, 3, DIA_14])
    aba.append(['000999999', '3', '14/08/2026'])
    livro.save(caminho)
    livro.close()

    resultado, consultou = resolver_data_com_edi(
        registro, lambda: carregar_indice_edi(caminho),
    )

    assert consultou is True
    assert resultado['data'] == '14/08/2026'


@pytest.mark.parametrize('arquivo_existe', [False, True])
def test_base_ausente_ou_corrompida_mantem_a_validar(
    registro: dict[str, object], tmp_path: Path, arquivo_existe: bool,
) -> None:
    caminho = tmp_path / 'edi.xlsx'
    if arquivo_existe:
        caminho.write_bytes(b'nao e uma planilha')

    resultado, consultou = resolver_data_com_edi(
        registro, lambda: carregar_indice_edi(caminho),
    )

    assert consultou is True
    assert resultado['data'] is None
    assert classificar(resultado) == 1