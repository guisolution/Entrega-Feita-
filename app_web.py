import os
import sqlite3
import zipfile
from collections.abc import Iterator
from datetime import datetime
from functools import lru_cache
from pathlib import Path

import pypdfium2 as pdfium
import requests
from dotenv import load_dotenv
from flask import Flask, Response, abort, redirect, render_template, request, send_file, url_for
from PIL import Image
from werkzeug.utils import secure_filename

from canhotos import (
    TempoLeituraTessEsgotado,
    chamar_agente_tess,
    classificar,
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
NOME_ZIP = 'relatorios_canhotos.zip'
ERROS_DOCUMENTO = (OSError, ValueError, Image.DecompressionBombError, pdfium.PdfiumError)
CAMPOS = ('numero_nf', 'serie', 'data', 'assinado')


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
    try:
        yield from extrair_paginas(caminho)
    except ERROS_DOCUMENTO:
        abort(422, description='Confira o formato, a resolução e o limite de páginas.')


def _inicializar_banco(data_dir: Path) -> None:
    data_dir.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
        conn.execute('''CREATE TABLE IF NOT EXISTS registros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            origem TEXT NOT NULL,
            pagina INTEGER NOT NULL,
            ordem INTEGER NOT NULL,
            numero_nf TEXT,
            serie TEXT,
            data TEXT,
            assinado INTEGER,
            consulta_edi TEXT NOT NULL,
            pagina_bytes BLOB NOT NULL,
            validado INTEGER NOT NULL DEFAULT 0,
            criado_em TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )''')
        conn.execute('CREATE INDEX IF NOT EXISTS idx_registros_validacao ON registros(validado, id)')


def _itens_banco(conn: sqlite3.Connection) -> list[tuple[str, dict]]:
    linhas = conn.execute('SELECT * FROM registros ORDER BY id').fetchall()
    itens = []
    for linha in linhas:
        reg = {campo: linha[campo] for campo in CAMPOS}
        reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
        reg['consulta_edi'] = linha['consulta_edi']
        itens.append((linha['origem'], reg))
    return itens


def _gerar_relatorios(data_dir: Path) -> None:
    with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
        conn.row_factory = sqlite3.Row
        itens = _itens_banco(conn)
    relatorio_tmp = data_dir / '.relatorio.tmp.xlsx'
    ok_tmp = data_dir / '.canhotos-ok.tmp.xlsx'
    for caminho in (relatorio_tmp, ok_tmp):
        caminho.unlink(missing_ok=True)
    exportar_para_excel(itens, relatorio_tmp)
    exportar_canhotos_ok_para_excel(itens, ok_tmp)
    relatorio_tmp.replace(data_dir / NOME_RELATORIO)
    ok_tmp.replace(data_dir / NOME_CANHOTOS_OK)
    zip_tmp = data_dir / '.relatorios.tmp.zip'
    with zipfile.ZipFile(zip_tmp, 'w', compression=zipfile.ZIP_DEFLATED) as arquivo_zip:
        arquivo_zip.write(data_dir / NOME_RELATORIO, NOME_RELATORIO)
        arquivo_zip.write(data_dir / NOME_CANHOTOS_OK, NOME_CANHOTOS_OK)
    zip_tmp.replace(data_dir / NOME_ZIP)


def _contagens(data_dir: Path) -> dict[str, int]:
    with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
        conn.row_factory = sqlite3.Row
        itens = _itens_banco(conn)
        linhas = conn.execute('SELECT * FROM registros WHERE validado = 0').fetchall()
        pendentes = 0
        for linha in linhas:
            reg = {campo: linha[campo] for campo in CAMPOS}
            reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
            reg['consulta_edi'] = linha['consulta_edi']
            pendentes += int(classificar(reg) == 1)
    categorias = [classificar(reg) for _, reg in itens]
    return {'total': len(itens), 'ok': categorias.count(0), 'validar': pendentes, 'faltantes': categorias.count(2)}


def criar_app() -> Flask:
    """Cria o servidor local de upload, revisão persistente e downloads."""
    load_dotenv(Path(__file__).with_name('.env'), override=True)
    app = Flask(__name__)
    data_dir = Path(os.getenv('ENTREGA_DATA_DIR', Path(__file__).with_name('data'))).resolve()
    app.config.update(MAX_CONTENT_LENGTH=LIMITE_ARQUIVOS * LIMITE_BYTES + MARGEM_MULTIPART, DATA_DIR=str(data_dir))
    _inicializar_banco(data_dir)

    @app.get('/')
    def inicio() -> str:
        return render_template('index.html', contagens=_contagens(data_dir), limite_mb=LIMITE_MB,
            limite_paginas=LIMITE_PAGINAS, limite_arquivos=LIMITE_ARQUIVOS)

    @app.get('/revisoes')
    def revisoes() -> str:
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            conn.row_factory = sqlite3.Row
            linhas_todas = conn.execute('''SELECT id, origem, pagina, numero_nf, serie, data, assinado, consulta_edi
                FROM registros WHERE validado = 0 ORDER BY id DESC''').fetchall()
            linhas = []
            for linha in linhas_todas:
                reg = {campo: linha[campo] for campo in CAMPOS}
                reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
                reg['consulta_edi'] = linha['consulta_edi']
                if classificar(reg) == 1:
                    linhas.append(linha)
        return render_template('revisoes.html', registros=linhas)

    @app.get('/revisao/<int:registro_id>')
    def revisao(registro_id: int) -> str:
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            conn.row_factory = sqlite3.Row
            linha = conn.execute('SELECT * FROM registros WHERE id = ?', (registro_id,)).fetchone()
        if linha is None:
            abort(404)
        return render_template('revisao.html', registro=linha)

    @app.get('/pagina/<int:registro_id>')
    def pagina(registro_id: int) -> Response:
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            linha = conn.execute('SELECT pagina_bytes FROM registros WHERE id = ?', (registro_id,)).fetchone()
        if linha is None:
            abort(404)
        return Response(linha[0], mimetype='image/png', headers={'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff'})

    @app.post('/revisao/<int:registro_id>')
    def salvar_revisao(registro_id: int) -> Response:
        valor = request.form.get('data', '').strip()
        if valor:
            try:
                datetime.strptime(valor, '%d/%m/%Y')
            except ValueError:
                abort(400, description='Informe uma data válida no formato DD/MM/AAAA ou deixe em branco.')
            if len(valor) != 10:
                abort(400, description='Informe uma data válida no formato DD/MM/AAAA ou deixe em branco.')
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            linha = conn.execute('SELECT id FROM registros WHERE id = ?', (registro_id,)).fetchone()
            if linha is None:
                abort(404)
            conn.execute('UPDATE registros SET data = ?, validado = 1 WHERE id = ?', (valor, registro_id))
        _gerar_relatorios(data_dir)
        return redirect(url_for('revisoes', salvo='1'))

    @app.get('/download/<nome>')
    def download(nome: str) -> Response:
        nomes = {NOME_RELATORIO, NOME_CANHOTOS_OK, NOME_ZIP}
        if nome not in nomes:
            abort(404)
        caminho = (data_dir / nome).resolve()
        if caminho.parent != data_dir or not caminho.is_file():
            abort(404)
        return send_file(caminho, as_attachment=True, download_name=nome, conditional=True)

    @app.post('/relatorio')
    def processar() -> Response:
        if request.headers.get('X-Canhotos-Local') != '1':
            abort(403)
        arquivos = request.files.getlist('arquivo')
        if not 1 <= len(arquivos) <= LIMITE_ARQUIVOS:
            abort(400, description='Quantidade de arquivos fora do limite.')
        chave_api = os.getenv('TESS_API_KEY', '').strip()
        try:
            agente_id = int(os.getenv('TESS_AGENT_ID', ''))
            workspace_id = int(os.getenv('TESS_WORKSPACE_ID', ''))
        except ValueError:
            abort(503, description='Confira a configuração da Tess no arquivo .env.')
        if not chave_api or min(agente_id, workspace_id) < 1:
            abort(503, description='Confira a configuração da Tess no arquivo .env.')

        obter_indice_edi = lru_cache(maxsize=1)(carregar_indice_edi)
        pendentes = []
        with requests.Session() as sessao:
            sessao.headers.update({'Authorization': f'Bearer {chave_api}', 'x-workspace-id': str(workspace_id)})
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
                caminho = data_dir / f'.upload-{indice}{extensao}'
                caminho.write_bytes(conteudo)
                try:
                    _validar_documento(caminho)
                    for pagina_num, imagem in enumerate(_paginas(caminho), start=1):
                        try:
                            registros = chamar_agente_tess(imagem, agente_id, sessao)
                        except TempoLeituraTessEsgotado as erro:
                            abort(504, description=f'A Tess não respondeu a tempo na etapa de {erro.etapa} (arquivo {indice}, página {pagina_num}).')
                        for ordem, registro in enumerate(registros, start=1):
                            registro, consultou = resolver_data_com_edi(registro, obter_indice_edi)
                            registro['consulta_edi'] = descrever_consulta_edi(registro, consultou)
                            classificar(registro)
                            origem = f'{nome.name} | pagina {pagina_num} | canhoto {ordem}'
                            pendentes.append((origem, pagina_num, ordem, registro, imagem))
                except ERROS_DOCUMENTO:
                    abort(422, description='Documento inválido no lote.')
                except (requests.RequestException, RuntimeError, KeyError, IndexError, TypeError) as erro:
                    app.logger.warning('Falha na análise Tess: %s', type(erro).__name__)
                    abort(502, description='Não foi possível gerar o relatório com a Tess.')
                finally:
                    caminho.unlink(missing_ok=True)
        try:
            with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
                for origem, pagina_num, ordem, registro, imagem in pendentes:
                    conn.execute('''INSERT INTO registros
                        (origem, pagina, ordem, numero_nf, serie, data, assinado, consulta_edi, pagina_bytes, validado)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0)''',
                        (origem, pagina_num, ordem, registro['numero_nf'], registro['serie'], registro['data'],
                         None if registro['assinado'] is None else int(registro['assinado']), registro['consulta_edi'], imagem))
            _gerar_relatorios(data_dir)
        except (requests.RequestException, RuntimeError, ValueError, KeyError, IndexError, TypeError) as erro:
            app.logger.warning('Falha ao gerar relatório: %s', type(erro).__name__)
            abort(502, description='Não foi possível gerar o relatório com a Tess.')
        contagens = _contagens(data_dir)
        pacote = send_file(data_dir / NOME_ZIP, mimetype='application/zip', as_attachment=True, download_name=NOME_ZIP)
        pacote.headers['X-Canhotos-Total'] = str(contagens['total'])
        pacote.headers['X-Canhotos-OK'] = str(contagens['ok'])
        pacote.headers['X-Canhotos-Validar'] = str(contagens['validar'])
        pacote.headers['X-Canhotos-Faltantes'] = str(contagens['faltantes'])
        pacote.headers['Cache-Control'] = 'no-store'
        pacote.headers['X-Content-Type-Options'] = 'nosniff'
        return pacote

    return app
