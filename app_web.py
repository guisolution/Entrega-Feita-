import base64
import os
from collections.abc import Iterator
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

import pypdfium2 as pdfium
import requests
from dotenv import load_dotenv
from flask import (
    Flask, Response, abort, current_app, jsonify, render_template, request, send_file,
)
from PIL import Image
from werkzeug.utils import secure_filename

from canhotos import (
    TempoLeituraTessEsgotado,
    caminho_saida_ok,
    chamar_agente_tess,
    descrever_consulta_edi,
    exportar_canhotos_ok_para_excel,
    exportar_para_excel,
    extrair_paginas,
)
from edi import carregar_indice_edi, resolver_data_com_edi

LIMITE_ARQUIVOS = 5
LIMITE_MB = 12
LIMITE_BYTES = LIMITE_MB * 1024 * 1024
MARGEM_MULTIPART = 64 * 1024
LIMITE_PAGINAS = 10
FORMATOS_IMAGEM = {'.png': 'PNG', '.jpg': 'JPEG', '.jpeg': 'JPEG'}
EXTENSOES = ('.pdf', *FORMATOS_IMAGEM)
NOME_RELATORIO = 'relatorio_canhotos.xlsx'
NOME_CANHOTOS_OK = 'canhotos_ok.xlsx'
MIME_EXCEL = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
ERROS_DOCUMENTO = (OSError, ValueError, Image.DecompressionBombError, pdfium.PdfiumError)


def _validar_documento(caminho: Path) -> None:
    if caminho.suffix == '.pdf':
        with pdfium.PdfDocument(caminho) as pdf:
            if not 1 <= len(pdf) <= LIMITE_PAGINAS:
                raise ValueError('Quantidade de páginas fora do limite.')
    else:
        with Image.open(caminho, formats=[FORMATOS_IMAGEM[caminho.suffix]]) as imagem:
            if getattr(imagem, 'n_frames', 1) != 1:
                raise ValueError('Envie uma imagem sem animação.')
            imagem.verify()


def _paginas(caminho: Path) -> Iterator[bytes]:
    # Separa problemas de leitura do documento de erros da API.
    try:
        yield from extrair_paginas(caminho)
    except ERROS_DOCUMENTO:
        abort(422, description='Confira o formato, a resolução e o limite de páginas.')


def _gerar_relatorio(
    caminhos: list[Path], saida: Path, saida_ok: Path | None = None,
) -> None:
    chave_api = os.getenv('TESS_API_KEY', '').strip()
    try:
        agente_id = int(os.getenv('TESS_AGENT_ID', ''))
        workspace_id = int(os.getenv('TESS_WORKSPACE_ID', ''))
    except ValueError:
        abort(503, description='Confira a configuração da Tess no arquivo .env.')
    if not chave_api or min(agente_id, workspace_id) < 1:
        abort(503, description='Confira a configuração da Tess no arquivo .env.')

    # Não abre a planilha se o relatório não tiver uma dúvida de dia elegível.
    obter_indice_edi = lru_cache(maxsize=1)(carregar_indice_edi)

    itens = []
    with requests.Session() as sessao:
        sessao.headers.update({
            'Authorization': f'Bearer {chave_api}',
            'x-workspace-id': str(workspace_id),
        })
        for arquivo, caminho in enumerate(caminhos, start=1):
            for pagina, imagem in enumerate(_paginas(caminho), start=1):
                try:
                    registros = chamar_agente_tess(imagem, agente_id, sessao)
                    print('JSON BRUTO TESS:', registros)
                except TempoLeituraTessEsgotado as erro:
                    current_app.logger.warning(
                        'Tempo de leitura da Tess esgotado: etapa=%s '
                        'arquivo=%d pagina=%d limite_leitura=%ds',
                        erro.etapa, arquivo, pagina, erro.limite_segundos,
                    )
                    abort(
                        504,
                        description=(
                            f'A Tess não respondeu a tempo na etapa de {erro.etapa} '
                            f'(arquivo {arquivo}, página {pagina}).'
                        ),
                    )
                for ordem, registro in enumerate(registros, start=1):
                    registro, consultou = resolver_data_com_edi(registro, obter_indice_edi)
                    registro['consulta_edi'] = descrever_consulta_edi(registro, consultou)
                    origem = f'{caminho.name} | pagina {pagina} | canhoto {ordem}'
                    itens.append((origem, registro))

    destino_ok = saida_ok or caminho_saida_ok(saida)
    exportar_para_excel(itens, saida)
    exportar_canhotos_ok_para_excel(itens, destino_ok)


def criar_app() -> Flask:
    """Cria o servidor local de upload e download de relatórios."""
    load_dotenv(Path(__file__).with_name('.env'), override=True)
    app = Flask(__name__)
    app.config.update(
        MAX_CONTENT_LENGTH=LIMITE_ARQUIVOS * LIMITE_BYTES + MARGEM_MULTIPART,
        TRUSTED_HOSTS=['127.0.0.1', 'localhost'],
    )

    @app.get('/')
    def inicio() -> str:
        return render_template(
            'index.html',
            extensoes=','.join(EXTENSOES),
            limite_mb=LIMITE_MB,
            limite_bytes=LIMITE_BYTES,
            limite_paginas=LIMITE_PAGINAS,
            nome_relatorio=NOME_RELATORIO,
            nome_canhotos_ok=NOME_CANHOTOS_OK,
            limite_arquivos=LIMITE_ARQUIVOS,
        )

    @app.post('/relatorio')
    def baixar_relatorio() -> Response:
        # Impede envios por formulários de outros sites. Não habilite CORS nesta rota.
        if request.headers.get('X-Canhotos-Local') != '1':
            abort(403)
        arquivos = request.files.getlist('arquivo')
        if not 1 <= len(arquivos) <= LIMITE_ARQUIVOS:
            abort(400, description='Quantidade de arquivos fora do limite.')
        with TemporaryDirectory(prefix='canhotos-') as temporario:
            pasta = Path(temporario)
            caminhos = []
            saida = pasta / NOME_RELATORIO
            saida_ok = pasta / NOME_CANHOTOS_OK
            for indice, arquivo in enumerate(arquivos, start=1):
                nome = Path(secure_filename(arquivo.filename or ''))
                extensao = nome.suffix.lower()
                if extensao not in EXTENSOES:
                    abort(415, description='Envie um PDF, PNG ou JPEG.')
                conteudo = arquivo.stream.read(LIMITE_BYTES + 1)
                if not conteudo:
                    abort(400, description='O arquivo está vazio.')
                if len(conteudo) > LIMITE_BYTES:
                    abort(413)

                # O índice diferencia nomes iguais sem perder a rastreabilidade.
                prefixo = f'{indice:02d}_' if len(arquivos) > 1 else ''
                caminho = pasta / f'{prefixo}{nome.stem[:100]}{extensao}'
                caminho.write_bytes(conteudo)
                try:
                    _validar_documento(caminho)
                except ERROS_DOCUMENTO:
                    abort(422, description='Documento inválido no lote.')
                caminhos.append(caminho)
            try:
                _gerar_relatorio(caminhos, saida, saida_ok)
            except (requests.RequestException, RuntimeError, ValueError, KeyError, IndexError, TypeError) as erro:
                import traceback
                traceback.print_exc()
                # Respostas da Tess podem conter dados do documento. Não registre o corpo.
                app.logger.warning('Falha ao gerar relatório: %s', type(erro).__name__)
                abort(502, description='Não foi possível gerar o relatório com a Tess.')
            bytes_relatorio = saida.read_bytes()
            bytes_ok = saida_ok.read_bytes()

        if 'application/json' in request.headers.get('Accept', ''):
            resposta = jsonify({
                'arquivos': [
                    {
                        'nome': NOME_RELATORIO,
                        'conteudo_base64': base64.b64encode(bytes_relatorio).decode('ascii'),
                    },
                    {
                        'nome': NOME_CANHOTOS_OK,
                        'conteudo_base64': base64.b64encode(bytes_ok).decode('ascii'),
                    },
                ],
            })
            resposta.headers['Cache-Control'] = 'no-store'
            resposta.headers['X-Content-Type-Options'] = 'nosniff'
            return resposta

        relatorio = BytesIO(bytes_relatorio)
        resposta = send_file(relatorio, mimetype=MIME_EXCEL, as_attachment=True,
                             download_name=NOME_RELATORIO)
        resposta.headers['Cache-Control'] = 'no-store'
        resposta.headers['X-Content-Type-Options'] = 'nosniff'
        return resposta

    return app
