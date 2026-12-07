from datetime import date
from pathlib import Path

import pytest

import app_web

INDICE = {(106383, 1): {date(2025, 5, 19)}}


@pytest.fixture
def ambiente(monkeypatch):
    monkeypatch.setenv('TESS_API_KEY', 'chave-falsa')
    monkeypatch.setenv('TESS_AGENT_ID', '1')
    monkeypatch.setenv('TESS_WORKSPACE_ID', '1')
    monkeypatch.setattr(app_web, 'carregar_indice_edi', lambda: INDICE)
    monkeypatch.setattr(app_web, '_paginas', lambda caminho: iter([b'img']))


def _executar(monkeypatch, registros, tmp_path):
    capturado = {}
    monkeypatch.setattr(app_web, 'chamar_agente_tess', lambda img, ag, sess: registros)
    monkeypatch.setattr(app_web, 'exportar_para_excel',
                        lambda itens, saida: capturado.update(itens=itens))
    app_web._gerar_relatorio([Path('canhoto.pdf')], tmp_path / 'saida.xlsx')
    return [registro for _, registro in capturado['itens']]


def test_gerar_relatorio_completa_data_parcial_pela_edi(ambiente, monkeypatch, tmp_path):
    registros = [{'numero_nf': '106383', 'serie': '1', 'data': '19/05', 'assinado': True}]
    resultado = _executar(monkeypatch, registros, tmp_path)
    assert resultado[0]['data'] == '19/05/2025'


def test_gerar_relatorio_nao_altera_data_completa(ambiente, monkeypatch, tmp_path):
    registros = [{'numero_nf': '106383', 'serie': '1', 'data': '20/05/2025', 'assinado': True}]
    resultado = _executar(monkeypatch, registros, tmp_path)
    assert resultado[0]['data'] == '20/05/2025'
