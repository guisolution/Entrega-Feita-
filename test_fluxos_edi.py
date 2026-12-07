import sys
from datetime import date
from pathlib import Path
from unittest.mock import MagicMock, Mock

import pytest

import app_web
import canhotos


@pytest.mark.parametrize('modo', ['web', 'cli'])
@pytest.mark.parametrize('duvida_no_dia', [False, True])
def test_fluxo_web_e_cli_so_carrega_edi_quando_necessario(
    modo: str, duvida_no_dia: bool, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    entrada = tmp_path / 'pagina.png'
    entrada.touch()
    saida = tmp_path / 'relatorio.xlsx'
    registro = {'numero_nf': '000999999', 'serie': '3', 'data': None, 'assinado': True}
    if duvida_no_dia:
        registro['candidatas'] = ['19/08/2026', '14/08/2026']
    registros = [registro, dict(registro), {**registro, 'data': ''}]
    modulo = app_web if modo == 'web' else canhotos
    monkeypatch.setenv('TESS_API_KEY', 'valor-ficticio-de-teste')
    monkeypatch.setenv('TESS_AGENT_ID', '1')
    monkeypatch.setenv('TESS_WORKSPACE_ID', '1')
    monkeypatch.setattr(modulo.requests, 'Session', MagicMock())
    monkeypatch.setattr(modulo, 'extrair_paginas', Mock(return_value=[b'pagina']))
    monkeypatch.setattr(modulo, 'chamar_agente_tess', Mock(return_value=registros))
    exportar = Mock()
    carregar = Mock(return_value={(999999, 3): {date(2026, 8, 14)}})
    monkeypatch.setattr(modulo, 'carregar_indice_edi', carregar)
    monkeypatch.setattr(modulo, 'exportar_para_excel', exportar)

    if modo == 'web':
        app_web._gerar_relatorio([entrada], saida)
    else:
        monkeypatch.setattr(canhotos, 'load_dotenv', Mock())
        monkeypatch.setattr(sys, 'argv', ['canhotos.py', str(entrada), '-o', str(saida)])
        canhotos.principal()

    assert carregar.call_count == int(duvida_no_dia)
    exportar.assert_called_once()
    itens, destino = exportar.call_args.args
    assert destino == saida
    data_esperada = '14/08/2026' if duvida_no_dia else None
    assert [item['data'] for _, item in itens] == [data_esperada, data_esperada, '']
    assert all('candidatas' not in item for _, item in itens)
