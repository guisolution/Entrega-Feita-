(() => {
  'use strict';

  const MAX_FILES = 5;
  const MAX_BYTES = 12 * 1024 * 1024;
  const ALLOWED = new Set(['pdf', 'png', 'jpg', 'jpeg']);
  const formNodes = [
    {drop: document.querySelector('#dropzone'), list: document.querySelector('#fileList'), button: document.querySelector('#processButton'), hint: document.querySelector('#selectionHint'), error: document.querySelector('#formError'), status: document.querySelector('#processStatus')},
    {drop: document.querySelector('#dropzoneAlt'), list: document.querySelector('#fileListAlt'), button: document.querySelector('#processButtonAlt'), hint: document.querySelector('#selectionHintAlt'), error: document.querySelector('#formErrorAlt'), status: document.querySelector('#processStatusAlt')}
  ].filter(item => item.drop);
  const input = document.querySelector('#fileInput');
  const state = {files: [], processing: false, counts: {total: 0, ok: 0, validate: 0, missing: 0}, lastZip: null, lastUrl: null, objectUrls: new Map(), toastTimer: null};
  const errorMessages = {
    400: 'O envio está vazio ou fora do limite de documentos.',
    403: 'A solicitação foi bloqueada. Abra o painel pelo servidor local.',
    413: 'O lote ultrapassa o limite de envio permitido.',
    415: 'Use apenas PDF, PNG ou JPEG.',
    422: 'Um documento é inválido, tem resolução incompatível ou ultrapassa o limite de páginas.',
    502: 'O agente não conseguiu concluir a análise. Tente novamente.',
    503: 'Configure a chave e os IDs da Tess no arquivo .env antes de processar.',
    504: 'O agente demorou demais para responder. Tente novamente.'
  };

  function formatSize(bytes) {
    return bytes < 1024 * 1024 ? `${Math.max(1, Math.round(bytes / 1024))} KB` : `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }
  function extension(file) { return file.name.split('.').pop().toLowerCase(); }
  function showToast(message) {
    const toast = document.querySelector('#toast');
    toast.textContent = message;
    toast.classList.add('visible');
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(() => toast.classList.remove('visible'), 3000);
  }
  function clearObjectUrls() {
    for (const url of state.objectUrls.values()) URL.revokeObjectURL(url);
    state.objectUrls.clear();
  }
  function iconLabel(file) { return extension(file) === 'pdf' ? 'PDF' : 'IMG'; }
  function createFileRow(file, index) {
    const row = document.createElement('div'); row.className = 'file-row';
    const badge = document.createElement('span'); badge.className = `file-badge${extension(file) === 'pdf' ? '' : ' image'}`; badge.textContent = iconLabel(file);
    const meta = document.createElement('span'); meta.className = 'file-meta';
    const title = document.createElement('strong'); title.textContent = file.name; title.title = file.name;
    const size = document.createElement('small'); size.textContent = formatSize(file.size);
    meta.append(title, size);
    const status = document.createElement('span'); status.className = 'file-state'; status.textContent = 'Pronto';
    const remove = document.createElement('button'); remove.className = 'remove-file'; remove.type = 'button'; remove.textContent = '×'; remove.setAttribute('aria-label', `Remover ${file.name}`); remove.disabled = state.processing;
    remove.addEventListener('click', () => { state.files.splice(index, 1); renderFiles(); });
    row.append(badge, meta, status, remove); return row;
  }
  function renderFiles() {
    for (const node of formNodes) {
      node.list.replaceChildren();
      if (!state.files.length) {
        const empty = document.createElement('div'); empty.className = 'empty-files'; empty.textContent = 'Nenhum arquivo adicionado.'; node.list.append(empty);
      } else state.files.forEach((file, index) => node.list.append(createFileRow(file, index)));
      node.button.disabled = state.processing || !state.files.length;
      node.hint.textContent = state.files.length ? `${state.files.length} de ${MAX_FILES} arquivos selecionados` : `Até ${MAX_FILES} documentos por lote`;
      node.error.textContent = '';
    }
    renderPreview();
  }
  function renderPreview() {
    const frame = document.querySelector('#previewFrame');
    if (!frame) return;
    frame.replaceChildren();
    const file = state.files[0];
    if (!file) {
      const empty = document.createElement('div'); empty.className = 'preview-empty';
      for (const [tag, text] of [['span', '▧'], ['strong', 'Nenhum documento selecionado'], ['small', 'A pré-visualização aparecerá aqui']]) { const node = document.createElement(tag); node.textContent = text; empty.append(node); }
      frame.append(empty); document.querySelector('#previewCaption').textContent = 'Visualização local do arquivo original'; return;
    }
    let url = state.objectUrls.get(file);
    if (!url) { url = URL.createObjectURL(file); state.objectUrls.set(file, url); }
    if (extension(file) === 'pdf') {
      const viewer = document.createElement('iframe'); viewer.src = url; viewer.title = `Pré-visualização de ${file.name}`; frame.append(viewer);
    } else {
      const image = document.createElement('img'); image.src = url; image.alt = `Pré-visualização de ${file.name}`; frame.append(image);
    }
    document.querySelector('#previewCaption').textContent = file.name;
  }
  function addFiles(fileList) {
    const incoming = Array.from(fileList || []);
    if (!incoming.length) return;
    const combined = [...state.files];
    let error = '';
    for (const file of incoming) {
      if (!ALLOWED.has(extension(file))) { error = `${file.name}: use PDF, PNG ou JPEG.`; break; }
      if (!file.size) { error = `${file.name}: o arquivo está vazio.`; break; }
      if (file.size > MAX_BYTES) { error = `${file.name}: excede o limite de 12 MB.`; break; }
      if (combined.length >= MAX_FILES) { error = `O lote aceita até ${MAX_FILES} arquivos.`; break; }
      combined.push(file);
    }
    if (error) { for (const node of formNodes) node.error.textContent = error; return; }
    clearObjectUrls(); state.files = combined; input.value = ''; renderFiles();
  }
  function navTo(viewName) {
    const labels = {overview: 'Visão geral', process: 'Processar documentos', records: 'Canhotos', reports: 'Relatórios Excel'};
    document.querySelectorAll('.view').forEach(view => view.classList.toggle('active', view.id === `view-${viewName}`));
    document.querySelectorAll('.nav-link').forEach(button => button.classList.toggle('active', button.dataset.view === viewName));
    const crumb = document.querySelector('#breadcrumbCurrent'); if (crumb) crumb.textContent = labels[viewName] || 'Visão geral';
    window.scrollTo({top: 0, behavior: 'smooth'});
  }
  function updateCounts(counts) {
    const total = counts.total, ok = counts.ok, validate = counts.validate, missing = counts.missing;
    const set = (selector, value) => { const node = document.querySelector(selector); if (node) node.textContent = String(value); };
    set('#metricTotal', total); set('#breakdownTotal', total); set('#metricOk', ok); set('#metricValidate', validate); set('#metricMissing', missing);
    set('#legendOk', ok); set('#legendValidate', validate); set('#legendMissing', missing); set('#recordsOk', ok); set('#recordsValidate', validate); set('#recordsMissing', missing); set('#navReviewCount', validate);
    const percent = value => total ? `${(value / total * 100).toFixed(2)}%` : '0%';
    for (const [selector, value] of [['#barOk', ok], ['#barValidate', validate], ['#barMissing', missing]]) document.querySelector(selector).style.width = percent(value);
  }
  function renderSessionTables(files) {
    const recent = document.querySelector('#recentTable'); const records = document.querySelector('#recordsTable');
    recent.replaceChildren(); records.replaceChildren();
    if (!files.length) {
      const row = document.createElement('tr'); const cell = document.createElement('td'); cell.colSpan = 5; cell.className = 'table-empty'; cell.textContent = 'Ainda não há documentos nesta sessão. Inicie um processamento para começar.'; row.append(cell); recent.append(row);
      const r2 = document.createElement('tr'); const c2 = document.createElement('td'); c2.colSpan = 3; c2.className = 'table-empty'; c2.textContent = 'Nenhum resultado para exibir. Envie documentos para começar.'; r2.append(c2); records.append(r2); return;
    }
    for (const file of files) {
      const tr = document.createElement('tr');
      const fileCell = document.createElement('td'); const fileLabel = document.createElement('div'); fileLabel.className = 'table-file'; const badge = document.createElement('span'); badge.className = `file-badge${extension(file) === 'pdf' ? '' : ' image'}`; badge.textContent = iconLabel(file); const name = document.createElement('strong'); name.textContent = file.name; name.title = file.name; fileLabel.append(badge, name); fileCell.append(fileLabel);
      const type = document.createElement('td'); type.textContent = extension(file).toUpperCase(); const date = document.createElement('td'); date.textContent = new Intl.DateTimeFormat('pt-BR', {day: '2-digit', month: 'short', year: 'numeric'}).format(new Date());
      const status = document.createElement('td'); const pill = document.createElement('span'); pill.className = 'state-pill'; pill.textContent = 'Processado'; status.append(pill); const actions = document.createElement('td'); actions.textContent = '—'; tr.append(fileCell, type, date, status, actions); recent.append(tr);
      const rr = tr.cloneNode(true); const cells = Array.from(rr.children); cells[1].textContent = 'Documento enviado'; cells.splice(3).forEach(cell => cell.remove()); const pill2 = document.createElement('span'); pill2.className = 'state-pill'; pill2.textContent = 'Incluído nos relatórios'; cells[2].replaceChildren(pill2); records.append(rr);
    }
  }
  function setProcessing(active) {
    state.processing = active;
    for (const node of formNodes) {
      node.button.disabled = active || !state.files.length; node.drop.disabled = active;
      node.drop.setAttribute('aria-disabled', String(active)); node.drop.style.opacity = active ? '.65' : '';
      node.status.classList.toggle('loading', active); node.status.textContent = active ? 'A agente está analisando os documentos. Isso pode levar alguns minutos…' : '';
    }
    renderFiles();
  }
  async function processFiles() {
    if (!state.files.length || state.processing) return;
    const uploaded = state.files.slice();
    const data = new FormData(); for (const file of uploaded) data.append('arquivo', file, file.name);
    setProcessing(true); for (const node of formNodes) node.error.textContent = '';
    try {
      const response = await fetch('/relatorio', {method: 'POST', body: data, headers: {'X-Canhotos-Local': '1', 'Accept': 'application/zip'}});
      if (!response.ok) throw new Error(errorMessages[response.status] || 'Não foi possível concluir o processamento.');
      const contentType = response.headers.get('content-type') || '';
      if (!contentType.includes('application/zip')) throw new Error('O servidor não retornou o pacote Excel esperado.');
      const counts = {total: Number(response.headers.get('X-Canhotos-Total') || 0), ok: Number(response.headers.get('X-Canhotos-OK') || 0), validate: Number(response.headers.get('X-Canhotos-Validar') || 0), missing: Number(response.headers.get('X-Canhotos-Faltantes') || 0)};
      const blob = await response.blob();
      if (state.lastUrl) URL.revokeObjectURL(state.lastUrl);
      state.lastZip = blob; state.lastUrl = URL.createObjectURL(blob); state.counts = counts; updateCounts(counts); renderSessionTables(uploaded);
      const link = document.createElement('a'); link.href = state.lastUrl; link.download = 'relatorios_canhotos.zip'; document.body.append(link); link.click(); link.remove();
      const downloadButton = document.querySelector('#downloadLatest'); if (downloadButton) downloadButton.disabled = false;
      const message = `${counts.total} canhoto(s) analisado(s). O pacote ZIP com os dois Excel foi baixado.`;
      for (const node of formNodes) node.status.textContent = message;
      state.files = []; clearObjectUrls(); input.value = ''; renderFiles(); showToast('Relatórios Excel prontos para baixar.');
    } catch (error) {
      for (const node of formNodes) { node.status.textContent = ''; node.error.textContent = error.message || 'Falha de conexão com o servidor local.'; }
    } finally { setProcessing(false); }
  }

  document.querySelectorAll('.nav-link').forEach(button => button.addEventListener('click', () => navTo(button.dataset.view)));
  document.querySelectorAll('[data-go]').forEach(button => button.addEventListener('click', () => navTo(button.dataset.go)));
  document.querySelectorAll('.banner-close').forEach(button => button.addEventListener('click', () => button.closest('.info-banner').remove()));
  document.querySelectorAll('.dropzone').forEach(zone => {
    zone.addEventListener('click', () => { if (!state.processing) input.click(); });
    zone.addEventListener('dragover', event => { event.preventDefault(); if (!state.processing) zone.classList.add('drag-active'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('drag-active'));
    zone.addEventListener('drop', event => { event.preventDefault(); zone.classList.remove('drag-active'); if (!state.processing) addFiles(event.dataTransfer.files); });
  });
  window.addEventListener('dragover', event => { if (event.dataTransfer.types.includes('Files')) event.preventDefault(); });
  window.addEventListener('drop', event => { if (event.dataTransfer.files.length) event.preventDefault(); });
  input.addEventListener('change', () => addFiles(input.files));
  formNodes.forEach(node => node.button.addEventListener('click', processFiles));
  document.querySelector('#downloadLatest').addEventListener('click', () => {
    if (!state.lastUrl) return;
    const link = document.createElement('a'); link.href = state.lastUrl; link.download = 'relatorios_canhotos.zip'; document.body.append(link); link.click(); link.remove();
  });
  window.addEventListener('beforeunload', clearObjectUrls);
  renderFiles(); updateCounts(state.counts);
})();
