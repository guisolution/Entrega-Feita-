(() => {
  'use strict';

  // =========================================================================
  // 1. CONTROLE DE ROTAÇÃO DA IMAGEM (Tela de Revisão / Validação)
  // =========================================================================
  let anguloAtual = 0;

  window.girarImagem = function (graus) {
    anguloAtual = (anguloAtual + graus) % 360;
    if (anguloAtual < 0) anguloAtual += 360;

    const inputAngulo = document.getElementById('angulo_rotacao');
    if (inputAngulo) {
      inputAngulo.value = anguloAtual;
    }

    atualizarTransformacao();
  };

  window.resetarGiro = function () {
    anguloAtual = 0;

    const inputAngulo = document.getElementById('angulo_rotacao');
    if (inputAngulo) {
      inputAngulo.value = 0;
    }

    atualizarTransformacao();
  };

  function atualizarTransformacao() {
    const img = document.getElementById('documento-imagem');
    const stage = document.getElementById('image-stage');
    if (!img || !stage) return;

    if (anguloAtual === 90 || anguloAtual === 270) {
      const w = img.offsetWidth;
      const h = img.offsetHeight;
      const maxW = stage.clientWidth - 24;
      const maxH = stage.clientHeight - 24;

      if (w && h) {
        const scale = Math.min(maxW / h, maxH / w, 1);
        img.style.transform = `rotate(${anguloAtual}deg) scale(${scale})`;
        return;
      }
    }

    img.style.transform = `rotate(${anguloAtual}deg) scale(1)`;
  }

  window.addEventListener('resize', atualizarTransformacao);
  document.getElementById('documento-imagem')?.addEventListener('load', () => {
    if (anguloAtual !== 0) atualizarTransformacao();
  });

  // =========================================================================
  // 2. UPLOAD E PROCESSAMENTO DE LOTES (Tela Inicial / Index)
  // =========================================================================
  const MAX_FILES = 5;
  const MAX_BYTES = 12 * 1024 * 1024;
  const allowed = new Set(['pdf', 'png', 'jpg', 'jpeg']);
  const state = { files: [], processing: false, objectUrl: null };

  const input = document.querySelector('#fileInput');
  const drop = document.querySelector('#dropzone');
  const list = document.querySelector('#fileList');
  const button = document.querySelector('#processButton');
  const hint = document.querySelector('#selectionHint');
  const errorNode = document.querySelector('#formError');
  const status = document.querySelector('#processStatus');

  // Só inicializa a lógica de upload se os elementos existirem na página atual
  if (!input || !drop || !list || !button) {
    return;
  }

  const ext = (file) => file.name.split('.').pop().toLowerCase();
  const size = (bytes) =>
    bytes < 1048576
      ? `${Math.max(1, Math.round(bytes / 1024))} KB`
      : `${(bytes / 1048576).toFixed(1)} MB`;

  function preview() {
    const frame = document.querySelector('#previewFrame');
    const caption = document.querySelector('#previewCaption');
    if (!frame || !caption) return;

    frame.replaceChildren();
    const file = state.files[0];

    if (!file) {
      const empty = document.createElement('div');
      empty.className = 'preview-empty';
      for (const [tag, text] of [
        ['span', '▧'],
        ['strong', 'Nenhum documento selecionado'],
        ['small', 'A pré-visualização aparecerá aqui']
      ]) {
        const el = document.createElement(tag);
        el.textContent = text;
        empty.append(el);
      }
      frame.append(empty);
      caption.textContent = 'Visualização local do arquivo original';
      return;
    }

    if (state.objectUrl) URL.revokeObjectURL(state.objectUrl);
    state.objectUrl = URL.createObjectURL(file);

    if (ext(file) === 'pdf') {
      const view = document.createElement('iframe');
      view.src = state.objectUrl;
      view.title = `Pré-visualização de ${file.name}`;
      frame.append(view);
    } else {
      const image = document.createElement('img');
      image.src = state.objectUrl;
      image.alt = `Pré-visualização de ${file.name}`;
      frame.append(image);
    }
    caption.textContent = file.name;
  }

  function render() {
    list.replaceChildren();
    if (!state.files.length) {
      const empty = document.createElement('div');
      empty.className = 'empty-files';
      empty.textContent = 'Nenhum arquivo adicionado.';
      list.append(empty);
    }

    state.files.forEach((file, index) => {
      const row = document.createElement('div');
      row.className = 'file-row';

      const badge = document.createElement('span');
      badge.className = `file-badge${ext(file) === 'pdf' ? '' : ' image'}`;
      badge.textContent = ext(file) === 'pdf' ? 'PDF' : 'IMG';

      const meta = document.createElement('span');
      meta.className = 'file-meta';
      const name = document.createElement('strong');
      name.textContent = file.name;
      const fileSize = document.createElement('small');
      fileSize.textContent = size(file.size);
      meta.append(name, fileSize);

      const remove = document.createElement('button');
      remove.className = 'remove-file';
      remove.type = 'button';
      remove.textContent = '×';
      remove.setAttribute('aria-label', `Remover ${file.name}`);
      remove.disabled = state.processing;
      remove.addEventListener('click', () => {
        state.files.splice(index, 1);
        render();
      });

      row.append(badge, meta, remove);
      list.append(row);
    });

    button.disabled = state.processing || !state.files.length;
    drop.disabled = state.processing;
    if (hint) {
      hint.textContent = state.files.length
        ? `${state.files.length} de ${MAX_FILES} arquivos selecionados`
        : `Até ${MAX_FILES} documentos por lote`;
    }
    preview();
  }

  function addFiles(fileList) {
    const incoming = Array.from(fileList || []);
    if (!incoming.length) return;

    const next = [...state.files];
    let error = '';

    for (const file of incoming) {
      if (!allowed.has(ext(file))) {
        error = `${file.name}: use PDF, PNG ou JPEG.`;
        break;
      }
      if (!file.size) {
        error = `${file.name}: arquivo vazio.`;
        break;
      }
      if (file.size > MAX_BYTES) {
        error = `${file.name}: excede 12 MB.`;
        break;
      }
      if (next.length >= MAX_FILES) {
        error = `O lote aceita até ${MAX_FILES} arquivos.`;
        break;
      }
      next.push(file);
    }

    if (errorNode) errorNode.textContent = error;
    if (error) return;

    state.files = next;
    input.value = '';
    render();
  }

  async function process() {
    if (!state.files.length || state.processing) return;
    state.processing = true;
    const files = state.files.slice();
    render();

    if (errorNode) errorNode.textContent = '';
    if (status) {
      status.classList.add('loading');
      status.textContent = 'A agente está analisando os documentos. Isso pode levar alguns minutos…';
    }

    const form = new FormData();
    files.forEach((file) => form.append('arquivo', file, file.name));
    const headers = { 'X-Canhotos-Local': '1' };

    const readError = async (response) => {
      const message = await response.text();
      return message.replace(/<[^>]*>/g, ' ').trim() || `Falha no processamento (${response.status}).`;
    };
    const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

    try {
      const start = await fetch('/relatorio/iniciar', { method: 'POST', body: form, headers });
      if (!start.ok) throw new Error(await readError(start));
      const { id } = await start.json();

      let failures = 0;
      for (;;) {
        await wait(2000);
        let job;
        try {
          const poll = await fetch(`/relatorio/status/${id}`, { headers, cache: 'no-store' });
          if (!poll.ok) throw new Error(await readError(poll));
          job = await poll.json();
          failures = 0;
        } catch (error) {
          if (++failures >= 5) throw error;
          continue;
        }

        if (job.estado === 'erro') throw new Error(job.mensagem || 'Falha no processamento.');
        if (job.estado === 'concluido') break;
        if (job.arquivo && status) {
          status.textContent = `A agente está analisando: arquivo ${job.arquivo} de ${job.total_arquivos}, página ${job.pagina}…`;
        }
      }

      const download = document.createElement('a');
      download.href = '/download/relatorios_canhotos.zip';
      download.download = 'relatorios_canhotos.zip';
      document.body.append(download);
      download.click();
      download.remove();

      if (status) {
        status.textContent = 'Análise concluída. Os relatórios estão disponíveis abaixo; revisões foram salvas localmente.';
      }
      state.files = [];
      render();
      await wait(800);
      window.location.reload();
    } catch (error) {
      if (status) status.textContent = '';
      if (errorNode) errorNode.textContent = error.message || 'Falha de conexão com o servidor local.';
    } finally {
      state.processing = false;
      render();
    }
  }

  drop.addEventListener('click', () => {
    if (!state.processing) input.click();
  });
  drop.addEventListener('dragover', (event) => {
    event.preventDefault();
    if (!state.processing) drop.classList.add('drag-active');
  });
  drop.addEventListener('dragleave', () => drop.classList.remove('drag-active'));
  drop.addEventListener('drop', (event) => {
    event.preventDefault();
    drop.classList.remove('drag-active');
    if (!state.processing) addFiles(event.dataTransfer.files);
  });

  window.addEventListener('dragover', (event) => {
    if (event.dataTransfer.types.includes('Files')) event.preventDefault();
  });
  window.addEventListener('drop', (event) => {
    if (event.dataTransfer.files.length) event.preventDefault();
  });

  input.addEventListener('change', () => addFiles(input.files));
  button.addEventListener('click', process);
  window.addEventListener('beforeunload', () => {
    if (state.objectUrl) URL.revokeObjectURL(state.objectUrl);
  });

  render();
})();