import os
import sqlite3
import zipfile
from collections.abc import Iterator
from datetime import datetime
from functools import lru_cache
from io import BytesIO
from pathlib import Path

import pypdfium2 as pdfium
import requests
import qrcode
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
NOMES_RELATORIO = (NOME_RELATORIO, NOME_CANHOTOS_OK)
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
        colunas = {linha[1] for linha in conn.execute('PRAGMA table_info(registros)')}
        if 'lote_id' not in colunas:
            conn.execute('ALTER TABLE registros ADD COLUMN lote_id INTEGER REFERENCES lotes(id)')
        conn.execute('''CREATE TABLE IF NOT EXISTS lotes (
            id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL, criado_em TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )''')
        conn.execute('CREATE INDEX IF NOT EXISTS idx_registros_validacao ON registros(validado, id)')
        conn.execute('CREATE INDEX IF NOT EXISTS idx_registros_lote ON registros(lote_id, id)')


def _itens_banco(conn: sqlite3.Connection, lote_id: int | None = None) -> list[tuple[str, dict]]:
    if lote_id is None:
        linhas = conn.execute('SELECT * FROM registros ORDER BY id').fetchall()
    else:
        linhas = conn.execute('SELECT * FROM registros WHERE lote_id = ? ORDER BY id', (lote_id,)).fetchall()
    itens = []
    for linha in linhas:
        reg = {campo: linha[campo] for campo in CAMPOS}
        reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
        reg['consulta_edi'] = linha['consulta_edi']
        itens.append((linha['origem'], reg))
    return itens


def _gerar_relatorios(data_dir: Path, lote_id: int | None = None) -> None:
    with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
        conn.row_factory = sqlite3.Row
        itens = _itens_banco(conn, lote_id)
    if lote_id is None:
        nomes = (NOME_RELATORIO, NOME_CANHOTOS_OK, NOME_ZIP)
        prefixo = ''
    else:
        nomes = (f'lote_{lote_id}_{NOME_RELATORIO}', f'lote_{lote_id}_{NOME_CANHOTOS_OK}', f'lote_{lote_id}_{NOME_ZIP}')
        prefixo = f'lote_{lote_id}_'
    relatorio_tmp = data_dir / f'.{prefixo}relatorio.tmp.xlsx'
    ok_tmp = data_dir / f'.{prefixo}canhotos-ok.tmp.xlsx'
    for caminho in (relatorio_tmp, ok_tmp):
        caminho.unlink(missing_ok=True)
    exportar_para_excel(itens, relatorio_tmp)
    exportar_canhotos_ok_para_excel(itens, ok_tmp)
    relatorio_tmp.replace(data_dir / nomes[0])
    ok_tmp.replace(data_dir / nomes[1])
    zip_tmp = data_dir / f'.{prefixo}relatorios.tmp.zip'
    with zipfile.ZipFile(zip_tmp, 'w', compression=zipfile.ZIP_DEFLATED) as arquivo_zip:
        arquivo_zip.write(data_dir / nomes[0], NOME_RELATORIO)
        arquivo_zip.write(data_dir / nomes[1], NOME_CANHOTOS_OK)
    zip_tmp.replace(data_dir / nomes[2])


def _contagens(data_dir: Path) -> dict[str, int]:
    with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
        conn.row_factory = sqlite3.Row
        itens = _itens_banco(conn)
        revisados = conn.execute('SELECT COUNT(*) FROM registros WHERE validado = 1').fetchone()[0]
        linhas = conn.execute('SELECT * FROM registros WHERE validado = 0').fetchall()
        pendentes = 0
        for linha in linhas:
            reg = {campo: linha[campo] for campo in CAMPOS}
            reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
            reg['consulta_edi'] = linha['consulta_edi']
            pendentes += int(classificar(reg) == 1)
    categorias = [classificar(reg) for _, reg in itens]
    return {'total': len(itens), 'ok': categorias.count(0), 'validar': pendentes, 'faltantes': categorias.count(2), 'revisados': revisados}


def criar_app() -> Flask:
    """Cria o servidor local de upload, revisão persistente e downloads."""
    load_dotenv(Path(__file__).with_name('.env'), override=True)
    app = Flask(__name__)
    data_dir = Path(os.getenv('ENTREGA_DATA_DIR', Path(__file__).with_name('data'))).resolve()
    app.config.update(MAX_CONTENT_LENGTH=LIMITE_ARQUIVOS * LIMITE_BYTES + MARGEM_MULTIPART, DATA_DIR=str(data_dir))
    _inicializar_banco(data_dir)

    @app.get('/')
    def inicio() -> str:
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            conn.row_factory = sqlite3.Row
            lotes = conn.execute('SELECT l.id, l.nome, l.criado_em, COUNT(r.id) AS total FROM lotes l LEFT JOIN registros r ON r.lote_id=l.id GROUP BY l.id ORDER BY l.id DESC').fetchall()
            faltantes = conn.execute('SELECT id, origem, numero_nf, serie, data, assinado FROM registros ORDER BY id DESC').fetchall()
        itens_faltantes = []
        for item in faltantes:
            reg = {'numero_nf': item['numero_nf'], 'serie': item['serie'], 'data': item['data'], 'assinado': None if item['assinado'] is None else bool(item['assinado'])}
            if classificar(reg) == 2:
                campos = []
                if not reg['data']: campos.append('Data de entrega (ausente)')
                if not reg['assinado']: campos.append('Assinatura (ausente/não confirmada)')
                itens_faltantes.append({'id': item['id'], 'origem': item['origem'], 'campos': ', '.join(campos)})
        return render_template('index.html', contagens=_contagens(data_dir), limite_mb=LIMITE_MB,
            limite_paginas=LIMITE_PAGINAS, limite_arquivos=LIMITE_ARQUIVOS, lotes=lotes, faltantes=itens_faltantes)

    @app.get('/mobile')
    def mobile() -> str:
        return render_template('mobile.html', limite_arquivos=LIMITE_ARQUIVOS, limite_mb=LIMITE_MB)

    @app.get('/qrcode.png')
    def qrcode_png() -> Response:
        base = os.getenv('PUBLIC_URL') or request.url_root
        imagem = qrcode.make(base.rstrip('/') + url_for('mobile'))
        saida = BytesIO()
        imagem.save(saida, format='PNG')
        saida.seek(0)
        return send_file(saida, mimetype='image/png', max_age=0)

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

    @app.get('/faltantes')
    def faltantes() -> str:
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            conn.row_factory = sqlite3.Row
            linhas = conn.execute('SELECT * FROM registros ORDER BY id DESC').fetchall()
        registros = []
        for linha in linhas:
            reg = {campo: linha[campo] for campo in CAMPOS}
            reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
            reg['consulta_edi'] = linha['consulta_edi']
            if classificar(reg) == 2:
                campos = []
                if not reg['data']: campos.append('Data de entrega (ausente)')
                if not reg['assinado']: campos.append('Assinatura (ausente/não confirmada)')
                registros.append({'id': linha['id'], 'origem': linha['origem'], 'campos': ', '.join(campos)})
        return render_template('faltantes.html', registros=registros)

    @app.get('/relatorios')
    def relatorios() -> str:
        with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
            conn.row_factory = sqlite3.Row
            lotes = conn.execute('SELECT l.id, l.nome, l.criado_em, COUNT(r.id) AS total FROM lotes l LEFT JOIN registros r ON r.lote_id=l.id GROUP BY l.id ORDER BY l.id DESC').fetchall()
        return render_template('relatorios.html', lotes=lotes)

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
            linha = conn.execute('SELECT id, lote_id FROM registros WHERE id = ?', (registro_id,)).fetchone()
            if linha is None:
                abort(404)
            conn.execute('UPDATE registros SET data = ?, validado = 1 WHERE id = ?', (valor, registro_id))
            lote_id = linha['lote_id'] if isinstance(linha, sqlite3.Row) else linha[1]
        _gerar_relatorios(data_dir)
        if lote_id is not None: _gerar_relatorios(data_dir, lote_id)
        return redirect(url_for('revisoes', salvo='1'))

    @app.get('/download/<nome>')
    def download(nome: str) -> Response:
        lote_id = request.args.get('lote_id', type=int)
        nomes = {NOME_RELATORIO, NOME_CANHOTOS_OK, NOME_ZIP}
        if nome not in nomes:
            abort(404)
        if lote_id is None:
            caminho = data_dir / nome
            download_nome = nome
        else:
            with sqlite3.connect(data_dir / 'revisoes.sqlite3') as conn:
                existe = conn.execute('SELECT 1 FROM lotes WHERE id=?', (lote_id,)).fetchone()
            if not existe: abort(404)
            caminho_nome = f'lote_{lote_id}_{nome}'
            caminho = data_dir / caminho_nome
            download_nome = caminho_nome
            if not caminho.is_file(): _gerar_relatorios(data_dir, lote_id)
        caminho = caminho.resolve()
        if caminho.parent != data_dir or not caminho.is_file(): abort(404)
        return send_file(caminho, as_attachment=True, download_name=download_nome, conditional=True)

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
                cur = conn.execute('INSERT INTO lotes (nome) VALUES (?)', (', '.join(Path(f.filename or 'arquivo').name for f in arquivos),))
                lote_id = cur.lastrowid
                for origem, pagina_num, ordem, registro, imagem in pendentes:
                    conn.execute('''INSERT INTO registros
                        (origem, pagina, ordem, numero_nf, serie, data, assinado, consulta_edi, pagina_bytes, validado, lote_id)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)''',
                        (origem, pagina_num, ordem, registro['numero_nf'], registro['serie'], registro['data'],
                         None if registro['assinado'] is None else int(registro['assinado']), registro['consulta_edi'], imagem, lote_id))
            _gerar_relatorios(data_dir)
            _gerar_relatorios(data_dir, lote_id)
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
