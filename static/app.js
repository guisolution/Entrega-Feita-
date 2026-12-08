(() => {
  'use strict';
  const MAX_FILES = 5, MAX_BYTES = 12 * 1024 * 1024;
  const allowed = new Set(['pdf', 'png', 'jpg', 'jpeg']);
  const state = {files: [], processing: false, objectUrl: null};
  const input = document.querySelector('#fileInput');
  const drop = document.querySelector('#dropzone');
  const list = document.querySelector('#fileList');
  const button = document.querySelector('#processButton');
  const hint = document.querySelector('#selectionHint');
  const errorNode = document.querySelector('#formError');
  const status = document.querySelector('#processStatus');
  const ext = file => file.name.split('.').pop().toLowerCase();
  const size = bytes => bytes < 1048576 ? `${Math.max(1, Math.round(bytes / 1024))} KB` : `${(bytes / 1048576).toFixed(1)} MB`;

  function preview() {
    const frame = document.querySelector('#previewFrame');
    const caption = document.querySelector('#previewCaption');
    frame.replaceChildren();
    const file = state.files[0];
    if (!file) {
      const empty = document.createElement('div'); empty.className = 'preview-empty';
      for (const [tag, text] of [['span', '▧'], ['strong', 'Nenhum documento selecionado'], ['small', 'A pré-visualização aparecerá aqui']]) { const el = document.createElement(tag); el.textContent = text; empty.append(el); }
      frame.append(empty); caption.textContent = 'Visualização local do arquivo original'; return;
    }
    if (state.objectUrl) URL.revokeObjectURL(state.objectUrl);
    state.objectUrl = URL.createObjectURL(file);
    if (ext(file) === 'pdf') { const view = document.createElement('iframe'); view.src = state.objectUrl; view.title = `Pré-visualização de ${file.name}`; frame.append(view); }
    else { const image = document.createElement('img'); image.src = state.objectUrl; image.alt = `Pré-visualização de ${file.name}`; frame.append(image); }
    caption.textContent = file.name;
  }
  function render() {
    list.replaceChildren();
    if (!state.files.length) { const empty = document.createElement('div'); empty.className = 'empty-files'; empty.textContent = 'Nenhum arquivo adicionado.'; list.append(empty); }
    state.files.forEach((file, index) => {
      const row = document.createElement('div'); row.className = 'file-row';
      const badge = document.createElement('span'); badge.className = `file-badge${ext(file) === 'pdf' ? '' : ' image'}`; badge.textContent = ext(file) === 'pdf' ? 'PDF' : 'IMG';
      const meta = document.createElement('span'); meta.className = 'file-meta'; const name = document.createElement('strong'); name.textContent = file.name; const fileSize = document.createElement('small'); fileSize.textContent = size(file.size); meta.append(name, fileSize);
      const remove = document.createElement('button'); remove.className = 'remove-file'; remove.type = 'button'; remove.textContent = '×'; remove.setAttribute('aria-label', `Remover ${file.name}`); remove.disabled = state.processing; remove.addEventListener('click', () => { state.files.splice(index, 1); render(); });
      row.append(badge, meta, remove); list.append(row);
    });
    button.disabled = state.processing || !state.files.length; drop.disabled = state.processing;
    hint.textContent = state.files.length ? `${state.files.length} de ${MAX_FILES} arquivos selecionados` : `Até ${MAX_FILES} documentos por lote`;
    preview();
  }
  function addFiles(fileList) {
    const incoming = Array.from(fileList || []); if (!incoming.length) return;
    const next = [...state.files]; let error = '';
    for (const file of incoming) {
      if (!allowed.has(ext(file))) { error = `${file.name}: use PDF, PNG ou JPEG.`; break; }
      if (!file.size) { error = `${file.name}: arquivo vazio.`; break; }
      if (file.size > MAX_BYTES) { error = `${file.name}: excede 12 MB.`; break; }
      if (next.length >= MAX_FILES) { error = `O lote aceita até ${MAX_FILES} arquivos.`; break; }
      next.push(file);
    }
    errorNode.textContent = error;
    if (error) return;
    state.files = next; input.value = ''; render();
  }
  async function process() {
    if (!state.files.length || state.processing) return;
    state.processing = true; const files = state.files.slice(); render(); errorNode.textContent = '';
    status.classList.add('loading'); status.textContent = 'A agente está analisando os documentos. Isso pode levar alguns minutos…';
    const form = new FormData(); files.forEach(file => form.append('arquivo', file, file.name));
    try {
      const response = await fetch('/relatorio', {method: 'POST', body: form, headers: {'X-Canhotos-Local': '1', 'Accept': 'application/zip'}});
      if (!response.ok) { const message = await response.text(); throw new Error(message.replace(/<[^>]*>/g, ' ').trim() || `Falha no processamento (${response.status}).`); }
      const archive = URL.createObjectURL(await response.blob());
      const download = document.createElement('a'); download.href = archive; download.download = 'relatorios_canhotos.zip'; document.body.append(download); download.click(); download.remove(); URL.revokeObjectURL(archive);
      status.textContent = 'Análise concluída. Os relatórios estão disponíveis abaixo; revisões foram salvas localmente.';
      state.files = []; render(); window.location.reload();
    } catch (error) { status.textContent = ''; errorNode.textContent = error.message || 'Falha de conexão com o servidor local.'; }
    finally { state.processing = false; render(); }
  }
  drop.addEventListener('click', () => { if (!state.processing) input.click(); });
  drop.addEventListener('dragover', event => { event.preventDefault(); if (!state.processing) drop.classList.add('drag-active'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('drag-active'));
  drop.addEventListener('drop', event => { event.preventDefault(); drop.classList.remove('drag-active'); if (!state.processing) addFiles(event.dataTransfer.files); });
  window.addEventListener('dragover', event => { if (event.dataTransfer.types.includes('Files')) event.preventDefault(); });
  window.addEventListener('drop', event => { if (event.dataTransfer.files.length) event.preventDefault(); });
  input.addEventListener('change', () => addFiles(input.files)); button.addEventListener('click', process);
  window.addEventListener('beforeunload', () => { if (state.objectUrl) URL.revokeObjectURL(state.objectUrl); });
  render();
})();
