from io import BytesIO
from unittest.mock import Mock

import pytest
from flask.testing import FlaskClient
from openpyxl import load_workbook
from PIL import Image

import app_web

CABECALHOS = {'X-Canhotos-Local': '1'}


@pytest.fixture
def cliente(monkeypatch: pytest.MonkeyPatch) -> FlaskClient:
    monkeypatch.setenv('TESS_API_KEY', 'credencial-ficticia-para-teste')
    monkeypatch.setenv('TESS_AGENT_ID', '1')
    monkeypatch.setenv('TESS_WORKSPACE_ID', '2')
    aplicativo = app_web.criar_app()
    aplicativo.config['TESTING'] = True
    return aplicativo.test_client()


@pytest.fixture
def agente(monkeypatch: pytest.MonkeyPatch) -> Mock:
    extrator = Mock(return_value=[{
        'numero_nf': '001', 'serie': '01', 'data': '25/11/2026', 'assinado': True,
    }])
    monkeypatch.setattr(app_web, 'chamar_agente_tess', extrator)
    return extrator


@pytest.fixture
def imagem_png() -> bytes:
    with Image.new('RGB', (24, 24), 'white') as imagem, BytesIO() as saida:
        imagem.save(saida, format='PNG')
        return saida.getvalue()


def test_inicio_exibe_upload_e_botao_de_download(cliente: FlaskClient) -> None:
    resposta = cliente.get('/')

    assert resposta.status_code == 200
    assert b'type="file"' in resposta.data
    assert b'Baixar relat' in resposta.data


def test_download_gera_planilha_real(
    cliente: FlaskClient, agente: Mock, imagem_png: bytes,
) -> None:
    resposta = cliente.post(
        '/relatorio', data={'arquivo': (BytesIO(imagem_png), '../../canhoto.PNG')},
        headers=CABECALHOS,
    )

    assert resposta.status_code == 200
    assert resposta.mimetype == app_web.MIME_EXCEL
    assert 'attachment' in resposta.headers['Content-Disposition']
    assert app_web.NOME_RELATORIO in resposta.headers['Content-Disposition']
    assert resposta.headers['Cache-Control'] == 'no-store'
    livro = load_workbook(BytesIO(resposta.data))
    try:
        aba = livro['Canhotos']
        assert aba['B2'].value == 1
        assert aba['A10'].value == '001'
        assert aba['A10'].comment.text == 'canhoto.png | pagina 1 | canhoto 1'
    finally:
        livro.close()
    agente.assert_called_once()


@pytest.mark.parametrize(('nome', 'conteudo', 'status'), [
    ('arquivo.txt', b'texto', 415),
    ('vazio.png', b'', 400),
    ('corrompido.png', b'nao e imagem', 422),
    ('corrompido.pdf', b'nao e pdf', 422),
])
def test_upload_invalido_nao_chama_tess(
    cliente: FlaskClient, agente: Mock, nome: str, conteudo: bytes, status: int,
) -> None:
    resposta = cliente.post(
        '/relatorio', data={'arquivo': (BytesIO(conteudo), nome)}, headers=CABECALHOS,
    )

    assert resposta.status_code == status
    agente.assert_not_called()


def test_upload_acima_do_limite(
    cliente: FlaskClient, agente: Mock, monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(app_web, 'LIMITE_BYTES', 4)

    resposta = cliente.post(
        '/relatorio', data={'arquivo': (BytesIO(b'12345'), 'canhoto.png')}, headers=CABECALHOS,
    )

    assert resposta.status_code == 413
    agente.assert_not_called()


def test_pdf_com_paginas_demais_e_rejeitado(cliente: FlaskClient, agente: Mock) -> None:
    with Image.new('RGB', (20, 20), 'white') as pagina, BytesIO() as pdf:
        pagina.save(pdf, 'PDF', save_all=True, append_images=[pagina] * app_web.LIMITE_PAGINAS)
        pdf.seek(0)
        resposta = cliente.post('/relatorio', data={'arquivo': (pdf, 'lote.pdf')}, headers=CABECALHOS)

    assert resposta.status_code == 422
    agente.assert_not_called()


def test_envio_sem_cabecalho_e_bloqueado(cliente: FlaskClient, agente: Mock) -> None:
    resposta = cliente.post('/relatorio')

    assert resposta.status_code == 403
    agente.assert_not_called()


def test_falha_da_tess_nao_expoe_detalhes(
    cliente: FlaskClient, agente: Mock, imagem_png: bytes, caplog: pytest.LogCaptureFixture,
) -> None:
    agente.side_effect = RuntimeError('conteudo-interno-ficticio')

    resposta = cliente.post(
        '/relatorio', data={'arquivo': (BytesIO(imagem_png), 'canhoto.png')}, headers=CABECALHOS,
    )

    assert resposta.status_code == 502
    assert b'conteudo-interno-ficticio' not in resposta.data
    assert 'conteudo-interno-ficticio' not in caplog.text


def test_lote_com_nomes_iguais_gera_um_excel(cliente: FlaskClient, agente: Mock, imagem_png: bytes) -> None:
    anexos = [(BytesIO(imagem_png), 'nota.png') for _ in range(2)]
    resposta = cliente.post('/relatorio', data={'arquivo': anexos}, headers=CABECALHOS)
    assert resposta.status_code == 200
    livro = load_workbook(BytesIO(resposta.data))
    try:
        aba = livro['Canhotos']
        assert aba['B2'].value == 2
        assert aba['A10'].comment.text.startswith('01_nota.png')
        assert aba['A11'].comment.text.startswith('02_nota.png')
    finally:
        livro.close()
    assert agente.call_count == 2


def test_rejeita_excesso_de_arquivos(cliente: FlaskClient, agente: Mock, imagem_png: bytes) -> None:
    anexos = [(BytesIO(imagem_png), 'nota.png') for _ in range(app_web.LIMITE_ARQUIVOS + 1)]
    resposta = cliente.post('/relatorio', data={'arquivo': anexos}, headers=CABECALHOS)
    assert resposta.status_code == 400
    agente.assert_not_called()
