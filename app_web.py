"""Servidor web local para upload, revisão persistente e exportação de canhotos."""

from __future__ import annotations

import os
import sqlite3
import zipfile
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import datetime
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from typing import Any
from urllib.parse import urlparse
from uuid import uuid4

import pypdfium2 as pdfium
import qrcode
import requests
from dotenv import load_dotenv
from flask import (
    Flask,
    Response,
    abort,
    redirect,
    render_template,
    request,
    send_file,
    url_for,
)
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
TIMEOUT_SQLITE_SEGUNDOS = 15.0
FORMATOS_IMAGEM = {'.png': 'PNG', '.jpg': 'JPEG', '.jpeg': 'JPEG'}
EXTENSOES = ('.pdf', *FORMATOS_IMAGEM)
NOME_BANCO = 'revisoes.sqlite3'
NOME_RELATORIO = 'relatorio_canhotos.xlsx'
NOME_CANHOTOS_OK = 'canhotos_ok.xlsx'
NOME_ZIP = 'relatorios_canhotos.zip'
NOMES_RELATORIO = (NOME_RELATORIO, NOME_CANHOTOS_OK)
ERROS_DOCUMENTO = (OSError, ValueError, Image.DecompressionBombError, pdfium.PdfiumError)
CAMPOS = ('numero_nf', 'serie', 'data', 'assinado')


@contextmanager
def _conectar_banco(data_dir: Path) -> Iterator[sqlite3.Connection]:
    """Abre conexão SQLite com transação, Row factory, timeout de lock e WAL."""
    conn = sqlite3.connect(data_dir / NOME_BANCO, timeout=TIMEOUT_SQLITE_SEGUNDOS)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute('PRAGMA journal_mode=WAL')
        conn.execute('PRAGMA foreign_keys=ON')
        with conn:
            yield conn
    finally:
        conn.close()


def _linha_para_registro(linha: sqlite3.Row) -> dict[str, Any]:
    """Converte uma linha do SQLite para o dicionário de domínio do canhoto."""
    reg: dict[str, Any] = {campo: linha[campo] for campo in CAMPOS}
    reg['assinado'] = None if linha['assinado'] is None else bool(linha['assinado'])
    if 'consulta_edi' in linha.keys():
        reg['consulta_edi'] = linha['consulta_edi']
    return reg


def _descrever_campos_faltantes(reg: dict[str, Any]) -> str:
    """Retorna os rótulos legíveis dos campos ausentes em canhotos incompletos."""
    campos: list[str] = []
    if not reg.get('data'):
        campos.append('Data de entrega (ausente)')
    if not reg.get('assinado'):
        campos.append('Assinatura (ausente/não confirmada)')
    return ', '.join(campos)


def _listar_faltantes(linhas: list[sqlite3.Row]) -> list[dict[str, Any]]:
    """Filtra registros classificados como informação faltante (grupo 2)."""
    faltantes: list[dict[str, Any]] = []
    for linha in linhas:
        reg = _linha_para_registro(linha)
        if classificar(reg) == 2:
            faltantes.append(
                {
                    'id': linha['id'],
                    'origem': linha['origem'],
                    'campos': _descrever_campos_faltantes(reg),
                }
            )
    return faltantes


def _verificar_mesma_origem() -> None:
    """Bloqueia requisições POST cross-site em formulários locais (anti-CSRF)."""
    sec_site = request.headers.get('Sec-Fetch-Site', '').strip().lower()
    if sec_site and sec_site not in {'same-origin', 'none'}:
        abort(403)
    origem = request.headers.get('Origin', '').strip()
    if origem and urlparse(origem).netloc != request.host:
        abort(403)
    referencia = request.headers.get('Referer', '').strip()
    if not origem and referencia and urlparse(referencia).netloc != request.host:
        abort(403)


def _validar_documento(caminho: Path) -> None:
    """Valida limites de páginas em PDFs e integridade/quadro único em imagens."""
    sufixo = caminho.suffix.lower()
    if sufixo == '.pdf':
        with pdfium.PdfDocument(caminho) as pdf:
            if not 1 <= len(pdf) <= LIMITE_PAGINAS:
                raise ValueError('Quantidade de páginas fora do limite.')
    elif sufixo in FORMATOS_IMAGEM:
        with Image.open(caminho, formats=[FORMATOS_IMAGEM[sufixo]]) as imagem:
            if getattr(imagem, 'n_frames', 1) != 1:
                raise ValueError('Envie uma imagem sem animação.')
            imagem.verify()
    else:
        raise ValueError('Formato de documento não suportado.')


def _paginas(caminho: Path) -> Iterator[bytes]:
    """Extrai páginas como PNG tratando erros de documento com HTTP 422."""
    try:
        yield from extrair_paginas(caminho)
    except ERROS_DOCUMENTO:
        abort(422, description='Confira o formato, a resolução e o limite de páginas.')


def _inicializar_banco(data_dir: Path) -> None:
    """Garante a estrutura de tabelas e índices do banco SQLite local."""
    data_dir.mkdir(parents=True, exist_ok=True)
    with _conectar_banco(data_dir) as conn:
        conn.execute(
            """CREATE TABLE IF NOT EXISTS lotes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nome TEXT NOT NULL,
                criado_em TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )"""
        )
        conn.execute(
            """CREATE TABLE IF NOT EXISTS registros (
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
                criado_em TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                lote_id INTEGER REFERENCES lotes(id)
            )"""
        )
        colunas = {linha['name'] for linha in conn.execute('PRAGMA table_info(registros)')}
        if 'lote_id' not in colunas:
            conn.execute('ALTER TABLE registros ADD COLUMN lote_id INTEGER REFERENCES lotes(id)')
        conn.execute('CREATE INDEX IF NOT EXISTS idx_registros_validacao ON registros(validado, id)')
        conn.execute('CREATE INDEX IF NOT EXISTS idx_registros_lote ON registros(lote_id, id)')


def _itens_banco(
    conn: sqlite3.Connection, lote_id: int | None = None
) -> list[tuple[str, dict[str, Any]]]:
    """Carrega registros do banco no formato esperado pelos exportadores Excel."""
    colunas_exportacao = 'origem, numero_nf, serie, data, assinado, consulta_edi'
    if lote_id is None:
        linhas = conn.execute(
            f'SELECT {colunas_exportacao} FROM registros ORDER BY id'
        ).fetchall()
    else:
        linhas = conn.execute(
            f'SELECT {colunas_exportacao} FROM registros WHERE lote_id = ? ORDER BY id',
            (lote_id,),
        ).fetchall()
    return [(linha['origem'], _linha_para_registro(linha)) for linha in linhas]


def _gerar_relatorios(data_dir: Path, lote_id: int | None = None) -> None:
    """Gera planilhas e pacote ZIP de forma atômica e segura para múltiplas threads."""
    with _conectar_banco(data_dir) as conn:
        itens = _itens_banco(conn, lote_id)

    prefixo = '' if lote_id is None else f'lote_{lote_id}_'
    nomes = (
        f'{prefixo}{NOME_RELATORIO}',
        f'{prefixo}{NOME_CANHOTOS_OK}',
        f'{prefixo}{NOME_ZIP}',
    )
    token = uuid4().hex
    relatorio_tmp = data_dir / f'.{prefixo}relatorio.{token}.tmp.xlsx'
    ok_tmp = data_dir / f'.{prefixo}canhotos-ok.{token}.tmp.xlsx'
    zip_tmp = data_dir / f'.{prefixo}relatorios.{token}.tmp.zip'

    try:
        exportar_para_excel(itens, relatorio_tmp)
        exportar_canhotos_ok_para_excel(itens, ok_tmp)
        with zipfile.ZipFile(zip_tmp, 'w', compression=zipfile.ZIP_DEFLATED) as arquivo_zip:
            arquivo_zip.write(relatorio_tmp, NOME_RELATORIO)
            arquivo_zip.write(ok_tmp, NOME_CANHOTOS_OK)
        relatorio_tmp.replace(data_dir / nomes[0])
        ok_tmp.replace(data_dir / nomes[1])
        zip_tmp.replace(data_dir / nomes[2])
    finally:
        for temporario in (relatorio_tmp, ok_tmp, zip_tmp):
            temporario.unlink(missing_ok=True)


def _contagens(data_dir: Path) -> dict[str, int]:
    """Calcula os totalizadores exibidos no painel e nos cabeçalhos HTTP."""
    with _conectar_banco(data_dir) as conn:
        linhas = conn.execute(
            'SELECT numero_nf, serie, data, assinado, consulta_edi, validado FROM registros ORDER BY id'
        ).fetchall()

    ok = 0
    validar = 0
    faltantes = 0
    revisados = 0
    for linha in linhas:
        grupo = classificar(_linha_para_registro(linha))
        validado = bool(linha['validado'])
        if validado:
            revisados += 1
        if grupo == 0:
            ok += 1
        elif grupo == 1 and not validado:
            validar += 1
        elif grupo == 2:
            faltantes += 1

    return {
        'total': len(linhas),
        'ok': ok,
        'validar': validar,
        'faltantes': faltantes,
        'revisados': revisados,
    }


def _consultar_lotes(conn: sqlite3.Connection) -> list[sqlite3.Row]:
    """Lista os lotes cadastrados com a respectiva contagem de registros."""
    return conn.execute(
        """SELECT l.id, l.nome, l.criado_em, COUNT(r.id) AS total
           FROM lotes l
           LEFT JOIN registros r ON r.lote_id = l.id
           GROUP BY l.id
           ORDER BY l.id DESC"""
    ).fetchall()


def criar_app() -> Flask:
    """Cria o servidor local de upload, revisão persistente e downloads."""
    load_dotenv(Path(__file__).with_name('.env'), override=True)
    app = Flask(__name__)
    data_dir = Path(os.getenv('ENTREGA_DATA_DIR', Path(__file__).with_name('data'))).resolve()
    app.config.update(
        MAX_CONTENT_LENGTH=LIMITE_ARQUIVOS * LIMITE_BYTES + MARGEM_MULTIPART,
        DATA_DIR=str(data_dir),
    )
    _inicializar_banco(data_dir)

    @app.get('/')
    def inicio() -> str:
        with _conectar_banco(data_dir) as conn:
            lotes = _consultar_lotes(conn)
            linhas = conn.execute(
                'SELECT id, origem, numero_nf, serie, data, assinado FROM registros ORDER BY id DESC'
            ).fetchall()
        return render_template(
            'index.html',
            contagens=_contagens(data_dir),
            limite_mb=LIMITE_MB,
            limite_paginas=LIMITE_PAGINAS,
            limite_arquivos=LIMITE_ARQUIVOS,
            lotes=lotes,
            faltantes=_listar_faltantes(linhas),
        )

    @app.get('/mobile')
    def mobile() -> str:
        return render_template(
            'mobile.html',
            limite_arquivos=LIMITE_ARQUIVOS,
            limite_mb=LIMITE_MB,
        )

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
        with _conectar_banco(data_dir) as conn:
            linhas_todas = conn.execute(
                """SELECT id, origem, pagina, numero_nf, serie, data, assinado, consulta_edi
                   FROM registros
                   WHERE validado = 0
                   ORDER BY id DESC"""
            ).fetchall()
        pendentes = [
            linha for linha in linhas_todas if classificar(_linha_para_registro(linha)) == 1
        ]
        return render_template('revisoes.html', registros=pendentes)

    @app.get('/faltantes')
    def faltantes() -> str:
        with _conectar_banco(data_dir) as conn:
            linhas = conn.execute(
                'SELECT id, origem, numero_nf, serie, data, assinado, consulta_edi FROM registros ORDER BY id DESC'
            ).fetchall()
        return render_template('faltantes.html', registros=_listar_faltantes(linhas))

    @app.get('/relatorios')
    def relatorios() -> str:
        with _conectar_banco(data_dir) as conn:
            lotes = _consultar_lotes(conn)
        return render_template('relatorios.html', lotes=lotes)

    @app.get('/revisao/<int:registro_id>')
    def revisao(registro_id: int) -> str:
        with _conectar_banco(data_dir) as conn:
            linha = conn.execute(
                """SELECT id, origem, pagina, ordem, numero_nf, serie, data,
                          assinado, consulta_edi, validado, criado_em, lote_id
                   FROM registros
                   WHERE id = ?""",
                (registro_id,),
            ).fetchone()
        if linha is None:
            abort(404)
        return render_template('revisao.html', registro=linha)

    @app.get('/pagina/<int:registro_id>')
    def pagina(registro_id: int) -> Response:
        with _conectar_banco(data_dir) as conn:
            linha = conn.execute(
                'SELECT pagina_bytes FROM registros WHERE id = ?',
                (registro_id,),
            ).fetchone()
        if linha is None:
            abort(404)
        return Response(
            linha['pagina_bytes'],
            mimetype='image/png',
            headers={
                'Cache-Control': 'no-store',
                'X-Content-Type-Options': 'nosniff',
            },
        )

    @app.post('/revisao/<int:registro_id>')
    def salvar_revisao(registro_id: int) -> Response:
        _verificar_mesma_origem()
        valor = request.form.get('data', '').strip()
        if valor:
            if len(valor) != 10:
                abort(
                    400,
                    description='Informe uma data válida no formato DD/MM/AAAA ou deixe em branco.',
                )
            try:
                datetime.strptime(valor, '%d/%m/%Y')
            except ValueError:
                abort(
                    400,
                    description='Informe uma data válida no formato DD/MM/AAAA ou deixe em branco.',
                )
        with _conectar_banco(data_dir) as conn:
            linha = conn.execute(
                'SELECT id, lote_id FROM registros WHERE id = ?',
                (registro_id,),
            ).fetchone()
            if linha is None:
                abort(404)
            conn.execute(
                'UPDATE registros SET data = ?, validado = 1 WHERE id = ?',
                (valor, registro_id),
            )
            lote_id = linha['lote_id']
        _gerar_relatorios(data_dir)
        if lote_id is not None:
            _gerar_relatorios(data_dir, lote_id)
        return redirect(url_for('revisoes', salvo='1'))

    @app.get('/download/<nome>')
    def download(nome: str) -> Response:
        lote_id = request.args.get('lote_id', type=int)
        nomes_permitidos = {NOME_RELATORIO, NOME_CANHOTOS_OK, NOME_ZIP}
        if nome not in nomes_permitidos:
            abort(404)
        if lote_id is None:
            caminho = data_dir / nome
            download_nome = nome
        else:
            with _conectar_banco(data_dir) as conn:
                existe = conn.execute(
                    'SELECT 1 FROM lotes WHERE id = ?',
                    (lote_id,),
                ).fetchone()
            if not existe:
                abort(404)
            caminho_nome = f'lote_{lote_id}_{nome}'
            caminho = data_dir / caminho_nome
            download_nome = caminho_nome
            if not caminho.is_file():
                _gerar_relatorios(data_dir, lote_id)
        caminho = caminho.resolve()
        if caminho.parent != data_dir or not caminho.is_file():
            abort(404)
        return send_file(
            caminho,
            as_attachment=True,
            download_name=download_nome,
            conditional=True,
        )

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
        pendentes: list[tuple[str, int, int, dict[str, Any], bytes]] = []
        nomes_lote: list[str] = []

        with requests.Session() as sessao:
            sessao.headers.update(
                {
                    'Authorization': f'Bearer {chave_api}',
                    'x-workspace-id': str(workspace_id),
                }
            )
            for indice, arquivo in enumerate(arquivos, start=1):
                nome_seguro = secure_filename(arquivo.filename or '')
                nome = Path(nome_seguro)
                extensao = nome.suffix.lower()
                if extensao not in EXTENSOES:
                    abort(415, description='Envie um PDF, PNG ou JPEG.')

                conteudo = arquivo.stream.read(LIMITE_BYTES + 1)
                if not conteudo:
                    abort(400, description='O arquivo está vazio.')
                if len(conteudo) > LIMITE_BYTES:
                    abort(413)

                nomes_lote.append(nome.name or f'arquivo_{indice}{extensao}')
                caminho = data_dir / f'.upload-{uuid4().hex}{extensao}'
                caminho.write_bytes(conteudo)
                try:
                    _validar_documento(caminho)
                    for pagina_num, imagem in enumerate(_paginas(caminho), start=1):
                        try:
                            registros = chamar_agente_tess(imagem, agente_id, sessao)
                        except TempoLeituraTessEsgotado as erro:
                            abort(
                                504,
                                description=(
                                    f'A Tess não respondeu a tempo na etapa de {erro.etapa} '
                                    f'(arquivo {indice}, página {pagina_num}).'
                                ),
                            )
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
            with _conectar_banco(data_dir) as conn:
                cur = conn.execute(
                    'INSERT INTO lotes (nome) VALUES (?)',
                    (', '.join(nomes_lote),),
                )
                lote_id = cur.lastrowid
                for origem, pagina_num, ordem, registro, imagem in pendentes:
                    conn.execute(
                        """INSERT INTO registros (
                               origem, pagina, ordem, numero_nf, serie, data,
                               assinado, consulta_edi, pagina_bytes, validado, lote_id
                           ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)""",
                        (
                            origem,
                            pagina_num,
                            ordem,
                            registro['numero_nf'],
                            registro['serie'],
                            registro['data'],
                            None if registro['assinado'] is None else int(registro['assinado']),
                            registro['consulta_edi'],
                            imagem,
                            lote_id,
                        ),
                    )
            _gerar_relatorios(data_dir)
            if lote_id is not None:
                _gerar_relatorios(data_dir, int(lote_id))
        except (sqlite3.Error, OSError, RuntimeError, ValueError, KeyError, IndexError, TypeError) as erro:
            app.logger.warning('Falha ao gerar relatório: %s', type(erro).__name__)
            abort(502, description='Não foi possível gerar o relatório com a Tess.')

        contagens = _contagens(data_dir)
        pacote = send_file(
            data_dir / NOME_ZIP,
            mimetype='application/zip',
            as_attachment=True,
            download_name=NOME_ZIP,
        )
        pacote.headers['X-Canhotos-Total'] = str(contagens['total'])
        pacote.headers['X-Canhotos-OK'] = str(contagens['ok'])
        pacote.headers['X-Canhotos-Validar'] = str(contagens['validar'])
        pacote.headers['X-Canhotos-Faltantes'] = str(contagens['faltantes'])
        pacote.headers['Cache-Control'] = 'no-store'
        pacote.headers['X-Content-Type-Options'] = 'nosniff'
        return pacote

    return app
