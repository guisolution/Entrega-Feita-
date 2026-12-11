import argparse
import io
import json
import logging
import os
import re
import time
from datetime import datetime
from functools import lru_cache
from pathlib import Path

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageOps

from edi import carregar_indice_edi, resolver_data_com_edi

GRUPOS = ('Canhotos ok', 'Canhotos a Validar', 'Canhotos com Informação faltante')
CHAVES = ('numero_nf', 'serie', 'data', 'assinado')
CHAVES_OPCIONAIS = ('consulta_edi',)
API_BASE = 'https://api.tess.im'
LIMITE_PIXELS = 40_000_000
TENTATIVAS_PROCESSAMENTO = 150
ESPERA_SEGUNDOS = 2
TENTATIVAS_429 = 6
ESPERA_MAXIMA_429 = 60
TIMEOUT_UPLOAD = (10, 90)
TIMEOUT_EXECUCAO = (10, 500)
ETAPA_UPLOAD = "upload"
ETAPA_EXECUCAO = "execução do agente"


def classificar(registro: dict) -> int:
    """Classifica o canhoto entre OK (0), A Validar (1) ou Informacao Faltante (2)."""
    if not isinstance(registro, dict):
        raise ValueError('Estrutura de dados do registro e invalida')
    chaves_registro = set(registro) - set(CHAVES_OPCIONAIS)
    if chaves_registro != set(CHAVES):
        raise ValueError('Estrutura de dados do registro e invalida')
    if 'consulta_edi' in registro and not isinstance(registro['consulta_edi'], str):
        raise ValueError('Campo consulta_edi fora do contrato')

    nf, serie, data, assinado = (registro[chave] for chave in CHAVES)

    for ident in (nf, serie):
        if ident is not None and not (isinstance(ident, str) and re.fullmatch(r'[0-9]+', ident)):
            raise ValueError(f'Identificador fora do contrato: {ident}')

    if assinado is not None and type(assinado) is not bool:
        raise ValueError(f'Campo assinado fora do contrato: {assinado}')

    if data not in ('', None):
        if not isinstance(data, str) or not re.fullmatch(r'[0-9]{2}/[0-9]{2}/[0-9]{4}', data):
            raise ValueError(f'Formato de data fora do contrato: {data}')
        try:
            datetime.strptime(data, '%d/%m/%Y')
        except ValueError:
            return 1  # Data invalida no calendario sobe para A Validar

    # Qualquer campo ilegivel/duvidoso (None) sobe para A Validar com prioridade
    if None in (nf, serie, data, assinado):
        return 1

    # Informacao faltante: identificadores existem, mas data vazia ou sem assinatura
    if not data or not assinado:
        return 2

    # Todos legiveis e completos
    return 0


def descrever_consulta_edi(registro: dict, consultou: bool) -> str:
    """Texto da coluna 'Consulta EDI' do relatório."""
    if not consultou:
        return 'Não consultado'
    if registro.get('data'):
        return 'Consultado - data confirmada'
    return 'Consultado - sem correspondência'


def caminho_saida_ok(caminho_relatorio: Path) -> Path:
    """Deriva o caminho padrão do segundo Excel contendo apenas os canhotos OK."""
    sufixo = caminho_relatorio.suffix or '.xlsx'
    return caminho_relatorio.with_name(f'{caminho_relatorio.stem}_ok{sufixo}')


def preparar_imagem(imagem: Image.Image) -> bytes:
    """Aplica correcao EXIF, verifica resolucao e desinclinacao suave em 300 DPI."""
    if imagem.width * imagem.height > LIMITE_PIXELS:
        raise ValueError('Imagem excede limite maximo de resolucao suportado')

    rgba = ImageOps.exif_transpose(imagem).convert('RGBA')
    base = Image.new('RGB', rgba.size, 'white')
    base.paste(rgba, mask=rgba.getchannel('A'))

    amostra = base.convert('L')
    amostra.thumbnail((900, 900))
    tinta = amostra.point(lambda p: 255 if p < 150 else 0)

    def calcular_variancia(angulo: float) -> float:
        rot = tinta.rotate(angulo, expand=True)
        coluna = rot.resize((1, rot.height), Image.Resampling.BOX)
        return sum(v ** 2 for v in coluna.tobytes()) * tinta.width

    pontos = {passo / 2: calcular_variancia(passo / 2) for passo in range(-10, 11)}
    melhor_angulo = max(pontos, key=pontos.get)

    if 0 < abs(melhor_angulo) < 5 and pontos[melhor_angulo] > pontos[0] * 1.25:
        base = base.rotate(melhor_angulo, Image.Resampling.BICUBIC, expand=True, fillcolor='white')

    saida = io.BytesIO()
    base.save(saida, format='PNG')
    if saida.tell() >= 31_000_000:
        raise ValueError('Arquivo PNG final excede o limite da API (32MB)')

    return saida.getvalue()


def extrair_paginas(caminho: Path):
    """Carrega imagens diretamente ou rasteriza PDFs a 300 DPI."""
    if caminho.suffix.lower() == '.pdf':
        import pypdfium2 as pdfium
        with pdfium.PdfDocument(caminho) as pdf:
            for pagina in pdf:
                try:
                    largura, altura = pagina.get_size()
                    escala = 300 / 72
                    if largura * altura * (escala ** 2) > LIMITE_PIXELS:
                        raise ValueError('Pagina PDF excede resolucao maxima')
                    bitmap = pagina.render(scale=escala)
                    try:
                        yield preparar_imagem(bitmap.to_pil())
                    finally:
                        bitmap.close()
                finally:
                    pagina.close()
    else:
        with Image.open(caminho) as img:
            total_quadros = getattr(img, 'n_frames', 1)
            for quadro in range(total_quadros):
                img.seek(quadro)
                yield preparar_imagem(img)


class TempoLeituraTessEsgotado(requests.exceptions.ReadTimeout):
    """Identifica em qual etapa da Tess o limite de leitura foi atingido."""

    def __init__(self, etapa: str, limite_segundos: int) -> None:
        self.etapa = etapa
        self.limite_segundos = limite_segundos
        super().__init__(f'Tess: limite de leitura de {limite_segundos}s em {etapa}.')


def _espera_429(resposta: requests.Response, tentativa: int) -> float:
    """Tempo indicado pela Tess (cabeçalho ou corpo); sem ele, 2, 4, 8... segundos."""
    valor = resposta.headers.get('Retry-After')
    if valor is None:
        try:
            valor = resposta.json().get('retry_after')
        except (ValueError, AttributeError):
            valor = None
    try:
        espera = float(valor)
    except (TypeError, ValueError):
        espera = 2.0 ** tentativa
    return min(max(espera, 1.0), ESPERA_MAXIMA_429)


def _com_espera_429(requisitar, etapa: str) -> requests.Response:
    """Repete a requisição enquanto a Tess responder 429 (limite de requisições)."""
    for tentativa in range(1, TENTATIVAS_429 + 1):
        resposta = requisitar()
        if resposta.status_code != 429 or tentativa == TENTATIVAS_429:
            break
        espera = _espera_429(resposta, tentativa)
        logging.warning('Tess: HTTP 429 em %s; nova tentativa em %.0fs', etapa, espera)
        time.sleep(espera)
    return resposta


def _post_tess(
    sessao: requests.Session,
    endereco: str,
    *,
    etapa: str,
    timeout: tuple[int, int],
    **opcoes: object,
) -> requests.Response:
    try:
        return _com_espera_429(
            lambda: sessao.post(
                endereco, timeout=timeout, allow_redirects=False, **opcoes
            ),
            etapa,
        )
    except requests.exceptions.ReadTimeout:
        # A Tess pode ter recebido o POST mesmo sem responder a tempo.
        raise TempoLeituraTessEsgotado(etapa, timeout[1]) from None


def verificar_resposta(resposta: requests.Response, etapa: str) -> None:
    """Rejeita erros HTTP sem incluir dados do documento na mensagem."""
    if not resposta.ok:
        raise RuntimeError(f'{etapa} - HTTP {resposta.status_code}')


def chamar_agente_tess(imagem_bytes: bytes, agente_id: int, sessao: requests.Session) -> list:
    """Faz upload da pagina no chat e executa o agente extrator."""
    resposta_upload = _post_tess(
        sessao,
        f'{API_BASE}/files',
        etapa=ETAPA_UPLOAD,
        timeout=TIMEOUT_UPLOAD,
        files={'file': ('pagina.png', imagem_bytes, 'image/png')},
        data={'process': 'true'},
    )
    verificar_resposta(resposta_upload, ETAPA_UPLOAD)
    file_id = int(resposta_upload.json()['id'])

    payload = {
        'file_ids': [file_id],
        'waitExecution': False,
        'temperature': '0',
        'messages': [{
            'role': 'user',
            'content': 'Examine a imagem anexa'
        }]
    }

    # O Tess processa o arquivo em segundo plano. Enquanto nao terminar, a API
    # responde 422 "not processed yet"; nesse caso esperamos e tentamos de novo.
    resposta_agente = None
    for _ in range(TENTATIVAS_PROCESSAMENTO):
        resposta_agente = _post_tess(
            sessao,
            f'{API_BASE}/agents/{agente_id}/execute',
            etapa=ETAPA_EXECUCAO,
            timeout=TIMEOUT_EXECUCAO,
            json=payload,
        )
        if resposta_agente.status_code == 422 and 'not processed yet' in resposta_agente.text:
            time.sleep(ESPERA_SEGUNDOS)
            continue
        break
    else:
        raise RuntimeError('Tempo esgotado aguardando o Tess processar o arquivo')

    verificar_resposta(resposta_agente, ETAPA_EXECUCAO)

    corpo = resposta_agente.json()
    respostas = corpo.get('responses') or []
    if not respostas:
        raise RuntimeError(f'Tess não retornou responses no corpo: {json.dumps(corpo, ensure_ascii=False)[:500]}')

    resposta_item = respostas[0]
    saida_bruta = resposta_item.get('output') or ''
    response_id = resposta_item.get('id')

    # Caso o execute retorne antes da LLM finalizar, faz polling pelo ID da resposta
    for _ in range(TENTATIVAS_PROCESSAMENTO):
        status = resposta_item.get('status')
        if saida_bruta.strip() or status in ('succeeded', 'failed', 'error'):
            break
        if not response_id:
            break
        time.sleep(ESPERA_SEGUNDOS)
        consulta = _com_espera_429(
            lambda: sessao.get(
                f'{API_BASE}/agent-responses/{response_id}',
                timeout=TIMEOUT_EXECUCAO,
                allow_redirects=False,
            ),
            'consulta do resultado do agente',
        )
        verificar_resposta(consulta, 'consulta do resultado do agente')
        resposta_item = consulta.json()
        saida_bruta = resposta_item.get('output') or ''

    texto_limpo = saida_bruta.strip()
    if not texto_limpo:
        raise RuntimeError(
            f"Agente Tess retornou saída vazia (status={resposta_item.get('status')}, "
            f"erro={resposta_item.get('error') or resposta_item.get('message')})"
        )

    if texto_limpo.startswith('```'):
        texto_limpo = texto_limpo.split('\n', 1)[-1].rsplit('```', 1)[0].strip()
    registros = json.loads(texto_limpo)

    if not isinstance(registros, list):
        raise ValueError('Extração retornou um formato inesperado.')

    return registros


def _extrair_item(item: tuple) -> tuple[str, dict, str]:
    """Normaliza tuplas de 2 ou 3 posições para (origem, registro, consulta_edi)."""
    origem, reg = item[0], item[1]
    edi = item[2] if len(item) > 2 else reg.get('consulta_edi', 'Não consultado')
    return origem, reg, edi


def exportar_para_excel(itens: list, caminho_saida: Path) -> None:
    """Gera a planilha de relatório completo: Resumo + 3 blocos ordenados + Consulta EDI."""
    livro = Workbook()
    aba = livro.active
    aba.title = 'Canhotos'

    blocos = [[], [], []]
    for item in itens:
        origem, reg, edi = _extrair_item(item)
        categoria = classificar(reg)
        blocos[categoria].append((origem, reg, edi))

    borda_fina = Side(style='thin', color='B0B0B0')
    borda_padrao = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)
    cor_cabecalho = PatternFill('solid', fgColor='F0F4F8')

    # 1. Bloco de Resumo (Top)
    aba.merge_cells('A1:B1')
    aba['A1'] = 'Resumo'
    aba['A1'].font = Font(bold=True, size=11)
    aba['A1'].alignment = Alignment(horizontal='center', vertical='center')
    aba['A1'].fill = cor_cabecalho
    aba['A1'].border = borda_padrao
    aba['B1'].border = borda_padrao

    rotulos_resumo = [
        ('Canhotos analisados:', len(itens)),
        ('Canhotos ok:', len(blocos[0])),
        ('Canhoto a validar:', len(blocos[1])),
        ('Canhotos com Informação faltante:', len(blocos[2])),
        (
            'Canhotos consultados no EDI:',
            sum(1 for bloco in blocos for _, _, edi in bloco if edi != 'Não consultado'),
        ),
    ]

    for idx, (rotulo, valor) in enumerate(rotulos_resumo, start=2):
        aba.cell(row=idx, column=1, value=rotulo).font = Font(bold=True, size=10)
        aba.cell(row=idx, column=1).border = borda_padrao
        aba.cell(row=idx, column=2, value=valor).font = Font(bold=False, size=10)
        aba.cell(row=idx, column=2).alignment = Alignment(horizontal='center')
        aba.cell(row=idx, column=2).border = borda_padrao

    linha_atual = 8

    # 2. Blocos de Canhotos
    nomes_colunas = ('Nota fiscal', 'Série', 'Data Entrega', 'Assinado', 'Consulta EDI')

    for titulo_bloco, lista_canhotos in zip(GRUPOS, blocos):
        # Cabecalho do grupo
        aba.merge_cells(start_row=linha_atual, start_column=1, end_row=linha_atual, end_column=5)
        celula_titulo = aba.cell(row=linha_atual, column=1, value=titulo_bloco)
        celula_titulo.font = Font(bold=True, size=11)
        celula_titulo.alignment = Alignment(horizontal='center', vertical='center')
        celula_titulo.fill = cor_cabecalho
        for col in range(1, 6):
            aba.cell(row=linha_atual, column=col).border = borda_padrao
        linha_atual += 1

        # Cabecalho das colunas
        for col_idx, nome_col in enumerate(nomes_colunas, start=1):
            c = aba.cell(row=linha_atual, column=col_idx, value=nome_col)
            c.font = Font(bold=True, size=10)
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.fill = PatternFill('solid', fgColor='E9ECEF')
            c.border = borda_padrao
        linha_atual += 1

        # Linhas de dados
        if not lista_canhotos:
            for col_idx in range(1, 6):
                c = aba.cell(row=linha_atual, column=col_idx, value='-')
                c.alignment = Alignment(horizontal='center')
                c.border = borda_padrao
            linha_atual += 1
        else:
            for origem, reg, edi in lista_canhotos:
                valores = [
                    reg['numero_nf'] if reg['numero_nf'] is not None else 'A validar',
                    reg['serie'] if reg['serie'] is not None else 'A validar',
                    reg['data'] if reg['data'] not in ('', None) else ('Em branco' if reg['data'] == '' else 'A validar'),
                    'Sim' if reg['assinado'] is True else ('Não' if reg['assinado'] is False else 'A validar'),
                    edi,
                ]
                for col_idx, val in enumerate(valores, start=1):
                    c = aba.cell(row=linha_atual, column=col_idx, value=val)
                    c.alignment = Alignment(horizontal='center' if col_idx > 1 else 'left')
                    c.border = borda_padrao
                    c.font = Font(size=10)
                    if col_idx <= 2:
                        c.number_format = '@'
                aba.cell(row=linha_atual, column=1).comment = Comment(origem, 'Origem')
                linha_atual += 1

        linha_atual += 2

    # Ajuste de larguras das colunas
    larguras = {'A': 32, 'B': 16, 'C': 20, 'D': 16, 'E': 34}
    for col_letra, largura in larguras.items():
        aba.column_dimensions[col_letra].width = largura

    with caminho_saida.open('xb') as f:
        livro.save(f)


def exportar_canhotos_ok_para_excel(itens: list, caminho_saida: Path) -> None:
    """Gera o segundo Excel contendo apenas os canhotos completos (OK), com NF, Série e Data de Entrega."""
    livro = Workbook()
    aba = livro.active
    aba.title = 'Canhotos OK'

    borda_fina = Side(style='thin', color='B0B0B0')
    borda_padrao = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)
    cor_cabecalho = PatternFill('solid', fgColor='E9ECEF')

    nomes_colunas = ('Nota Fiscal', 'Série', 'Data de Entrega')
    for col_idx, nome_col in enumerate(nomes_colunas, start=1):
        celula = aba.cell(row=1, column=col_idx, value=nome_col)
        celula.font = Font(bold=True, size=10)
        celula.alignment = Alignment(horizontal='center', vertical='center')
        celula.fill = cor_cabecalho
        celula.border = borda_padrao

    linha_atual = 2
    for item in itens:
        _, reg, _ = _extrair_item(item)
        # Inclui todo canhoto completo (OK), tenha vindo direto da imagem ou confirmado pelo EDI.
        if classificar(reg) == 0:
            valores = (reg['numero_nf'], reg['serie'], reg['data'])
            for col_idx, val in enumerate(valores, start=1):
                celula = aba.cell(row=linha_atual, column=col_idx, value=val)
                celula.alignment = Alignment(horizontal='center' if col_idx > 1 else 'left')
                celula.border = borda_padrao
                celula.font = Font(size=10)
                if col_idx <= 2:
                    celula.number_format = '@'
            linha_atual += 1

    larguras = {'A': 24, 'B': 14, 'C': 20}
    for col_letra, largura in larguras.items():
        aba.column_dimensions[col_letra].width = largura

    with caminho_saida.open('xb') as f:
        livro.save(f)


def principal() -> None:
    """Execucao principal via CLI com leitura do .env."""
    load_dotenv()
    logging.basicConfig(level=logging.INFO)

    parser = argparse.ArgumentParser(description='Processador de Canhotos via Agente Tess AI')
    parser.add_argument('arquivos', nargs='+', type=Path, help='Arquivos de imagem (PNG, JPG) ou PDF')
    parser.add_argument('-o', '--output', type=Path, required=True, help='Arquivo Excel de relatorio completo (.xlsx)')
    parser.add_argument(
        '--output-ok',
        type=Path,
        default=None,
        help='Arquivo Excel apenas com os canhotos OK (.xlsx). Padrao: <output>_ok.xlsx',
    )
    args = parser.parse_args()

    saida_ok = args.output_ok or caminho_saida_ok(args.output)

    if args.output.exists():
        parser.error(f'O arquivo de destino "{args.output}" ja existe. Escolha outro nome para nao sobrescrever.')
    if saida_ok.exists():
        parser.error(f'O arquivo de destino "{saida_ok}" ja existe. Escolha outro nome para nao sobrescrever.')
    if args.output.resolve() == saida_ok.resolve():
        parser.error('Os arquivos de relatorio e de canhotos OK precisam ter caminhos diferentes.')

    chave_api = os.getenv('TESS_API_KEY')
    agente_id_str = os.getenv('TESS_AGENT_ID')
    workspace_id_str = os.getenv('TESS_WORKSPACE_ID')

    if not chave_api or not agente_id_str or not workspace_id_str:
        logging.error('Variaveis de ambiente faltando. Verifique seu arquivo .env (TESS_API_KEY, TESS_AGENT_ID, TESS_WORKSPACE_ID).')
        raise SystemExit(1)

    try:
        agente_id = int(agente_id_str)
        workspace_id = int(workspace_id_str)
    except ValueError:
        logging.error('TESS_AGENT_ID e TESS_WORKSPACE_ID precisam ser numeros inteiros validos no seu .env.')
        raise SystemExit(1)

    obter_indice_edi = lru_cache(maxsize=1)(carregar_indice_edi)
    itens_processados = []
    num_arquivo = 0
    num_pagina = 0

    try:
        with requests.Session() as sessao:
            sessao.headers.update({
                'Authorization': f'Bearer {chave_api}',
                'x-workspace-id': str(workspace_id)
            })

            for num_arquivo, caminho in enumerate(args.arquivos, start=1):
                if not caminho.is_file():
                    logging.error(f'Arquivo nao encontrado: {caminho}')
                    raise FileNotFoundError(f'Arquivo inacessivel: {caminho}')

                num_pagina = 0
                for num_pagina, img_bytes in enumerate(extrair_paginas(caminho), start=1):
                    registros = chamar_agente_tess(img_bytes, agente_id, sessao)
                    logging.warning('BRUTO %s | pagina %s: %s', caminho.name, num_pagina, json.dumps(registros, ensure_ascii=False))
                    for ordem_canhoto, reg in enumerate(registros, start=1):
                        reg, consultou = resolver_data_com_edi(reg, obter_indice_edi)
                        reg['consulta_edi'] = descrever_consulta_edi(reg, consultou)
                        classificar(reg)
                        origem = f'{caminho.name} | pagina {num_pagina} | canhoto {ordem_canhoto}'
                        itens_processados.append((origem, reg))

        exportar_para_excel(itens_processados, args.output)
        exportar_canhotos_ok_para_excel(itens_processados, saida_ok)
        print(f'Processamento concluido com sucesso! Relatorio gerado em: {args.output}')
        print(f'Planilha de canhotos OK gerada em: {saida_ok}')

    except Exception as erro:
        logging.error('Falha na execucao: %s: %s (arquivo: %d, ultima pagina: %d)',
                      type(erro).__name__, erro, num_arquivo, num_pagina)
        raise SystemExit(1) from None


if __name__ == '__main__':
    principal()