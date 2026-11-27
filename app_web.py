import os
from collections.abc import Iterator
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

import pypdfium2 as pdfium
import requests
from dotenv import load_dotenv
from flask import Flask, Response, abort, render_template, request, send_file
from PIL import Image
from werkzeug.utils import secure_filename

from canhotos import chamar_agente_tess, exportar_para_excel, extrair_paginas
from edi import carregar_indice_edi, resolver_data_com_edi

LIMITE_ARQUIVOS = 5
LIMITE_MB = 12
LIMITE_BYTES = LIMITE_MB * 1024 * 1024
MARGEM_MULTIPART = 64 * 1024
LIMITE_PAGINAS = 10
FORMATOS_IMAGEM = {'.png': 'PNG', '.jpg': 'JPEG', '.jpeg': 'JPEG'}
EXTENSOES = ('.pdf', *FORMATOS_IMAGEM)
NOME_RELATORIO = 'relatorio_canhotos.xlsx'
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


def _gerar_relatorio(caminhos: list[Path], saida: Path) -> None:
    chave_api = os.getenv('TESS_API_KEY', '').strip()
    try:
        agente_id = int(os.getenv('TESS_AGENT_ID', ''))
        workspace_id = int(os.getenv('TESS_WORKSPACE_ID', ''))
    except ValueError:
        abort(503, description='Confira a configuração da Tess no arquivo .env.')
    if not chave_api or min(agente_id, workspace_id) < 1:
        abort(503, description='Confira a configuração da Tess no arquivo .env.')

    # Carrega a base EDI uma vez por relatorio; se estiver indisponivel, o indice vem vazio
    # e os canhotos duvidosos seguem para validacao manual.
    indice_edi = carregar_indice_edi()

    itens = []
    with requests.Session() as sessao:
        sessao.headers.update({
            'Authorization': f'Bearer {chave_api}',
            'x-workspace-id': str(workspace_id),
        })
        for caminho in caminhos:
            for pagina, imagem in enumerate(_paginas(caminho), start=1):
                registros = chamar_agente_tess(imagem, agente_id, sessao)
                for ordem, registro in enumerate(registros, start=1):
                    # Pre-validacao: so consulta a EDI quando a data esta parcial ou ha candidatas.
                    nf = registro.get('numero_nf')
                    serie = registro.get('serie')
                    data_lida = registro.get('data')
                    candidatas = registro.get('candidatas')
                    registro, consultou = resolver_data_com_edi(registro, indice_edi)
                    print(
                        f'EDI NF={nf!r} serie={serie!r} data_lida={data_lida!r} '
                        f'candidatas={candidatas!r} chaves_edi={len(indice_edi)} '
                        f"consultou={consultou} data_final={registro.get('data')!r}",
                        flush=True,
                    )
                    origem = f'{caminho.name} | pagina {pagina} | canhoto {ordem}'
                    itens.append((origem, registro))
    exportar_para_excel(itens, saida)


def criar_app() -> Flask:
    """Cria o servidor local de upload e download de relatórios."""
    load_dotenv(Path(__file__).with_name('.env'))
    app = Flask(__name__)
    app.config.update(
        MAX_CONTENT_LENGTH=LIMITE_ARQUIVOS * LIMITE_BYTES + MARGEM_MULTIPART,
        TRUSTED_HOSTS=['127.0.0.1', 'localhost'],
    )

    @app.get('/')
    def inicio() -> str:
        return render_template(
            'index.html', extensoes=','.join(EXTENSOES), limite_mb=LIMITE_MB,
            limite_bytes=LIMITE_BYTES, limite_paginas=LIMITE_PAGINAS,
            nome_relatorio=NOME_RELATORIO, limite_arquivos=LIMITE_ARQUIVOS,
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
                _gerar_relatorio(caminhos, saida)
            except (requests.RequestException, RuntimeError, ValueError, KeyError, IndexError, TypeError) as erro:
                # Respostas da Tess podem conter dados do documento. Não registre o corpo.
                app.logger.warning('Falha ao gerar relatório: %s', type(erro).__name__)
                abort(502, description='Não foi possível gerar o relatório com a Tess.')
            relatorio = BytesIO(saida.read_bytes())

        resposta = send_file(relatorio, mimetype=MIME_EXCEL, as_attachment=True,
                             download_name=NOME_RELATORIO)
        resposta.headers['Cache-Control'] = 'no-store'
        resposta.headers['X-Content-Type-Options'] = 'nosniff'
        return resposta

    return app