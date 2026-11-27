from datetime import date

import pytest
from openpyxl import Workbook

import edi

INDICE = {(106383, 1): {date(2025, 5, 19)}, (200, 1): {date(2025, 5, 19), date(2024, 5, 19)}}


def registro(data, nf='106383', serie='1', **extra):
    return {'numero_nf': nf, 'serie': serie, 'data': data, 'assinado': True, **extra}


@pytest.mark.parametrize('data', ['19/05', '19/??/2025', '19/05/????', '19/??'])
def test_data_parcial_e_detectada(data):
    assert edi.data_e_parcial(data)


@pytest.mark.parametrize('data', ['19/05/2025', '', None, '??/05/2025', 'lixo'])
def test_data_completa_vazia_ou_sem_dia_nao_e_parcial(data):
    assert not edi.data_e_parcial(data)


def test_data_completa_nao_consulta_edi():
    novo, consultou = edi.resolver_data_com_edi(registro('19/05/2025'), INDICE)
    assert not consultou and novo['data'] == '19/05/2025'


@pytest.mark.parametrize('data', ['', None])
def test_data_vazia_ou_ilegivel_nao_consulta_edi(data):
    novo, consultou = edi.resolver_data_com_edi(registro(data), INDICE)
    assert not consultou and novo['data'] == data


def test_dia_nao_reconhecido_nao_consulta_edi_e_vira_a_validar():
    novo, consultou = edi.resolver_data_com_edi(registro('??/05/2025'), INDICE)
    assert not consultou and novo['data'] is None


def test_ano_ausente_e_completado_pela_edi():
    novo, consultou = edi.resolver_data_com_edi(registro('19/05'), INDICE)
    assert consultou and novo['data'] == '19/05/2025'


def test_mes_desconhecido_e_completado_pela_edi():
    novo, _ = edi.resolver_data_com_edi(registro('19/??/2025'), INDICE)
    assert novo['data'] == '19/05/2025'


def test_candidatas_escolhe_a_que_existe_na_edi():
    novo, consultou = edi.resolver_data_com_edi(
        registro(None, candidatas=['19/05/2025', '14/05/2025']), INDICE)
    assert consultou and novo['data'] == '19/05/2025' and 'candidatas' not in novo


def test_candidatas_sem_correspondencia_vira_a_validar():
    novo, _ = edi.resolver_data_com_edi(registro(None, candidatas=['14/05/2025']), INDICE)
    assert novo['data'] is None


def test_ambiguidade_na_edi_vira_a_validar():
    novo, _ = edi.resolver_data_com_edi(registro('19/05', nf='200'), INDICE)
    assert novo['data'] is None


def test_nf_inexistente_na_edi_vira_a_validar():
    novo, _ = edi.resolver_data_com_edi(registro('19/05', nf='999'), INDICE)
    assert novo['data'] is None


def test_nf_ilegivel_com_data_parcial_vira_a_validar():
    novo, consultou = edi.resolver_data_com_edi(registro('19/05', nf=None), INDICE)
    assert consultou and novo['data'] is None


def test_carregar_indice_le_planilha_e_ignora_zeros_a_esquerda(tmp_path):
    livro = Workbook()
    aba = livro.active
    aba.append(['Nº NF-e', 'Sér', 'Dt. Confirm. Cliente'])
    aba.append(['000106383', '1', '19.05.2025'])
    aba.append(['abc', '1', '19.05.2025'])
    aba.append(['000106384', '1', 'invalida'])
    caminho = tmp_path / 'edi.xlsx'
    livro.save(caminho)
    assert edi.carregar_indice_edi(caminho) == {(106383, 1): {date(2025, 5, 19)}}


def test_carregar_indice_arquivo_inexistente_retorna_vazio(tmp_path):
    assert edi.carregar_indice_edi(tmp_path / 'nao_existe.xlsx') == {}


def test_carregar_indice_sem_colunas_esperadas_retorna_vazio(tmp_path):
    livro = Workbook()
    livro.active.append(['a', 'b'])
    caminho = tmp_path / 'ruim.xlsx'
    livro.save(caminho)
    assert edi.carregar_indice_edi(caminho) == {}
