(() => {
  'use strict';
  const input = document.querySelector('#cameraInput');
  const preview = document.querySelector('#photoPreview');
  const upload = document.querySelector('#upload');
  const clear = document.querySelector('#clearPhotos');
  const error = document.querySelector('#error');
  const status = document.querySelector('#status');
  const files = [];
  const urls = new Map();
  let busy = false;
  const limit = Number(window.MOBILE_LIMIT || 5);
  const maxBytes = Number(window.MOBILE_MAX_BYTES || 12 * 1024 * 1024);
  function render() {
    preview.replaceChildren();
    if (!files.length) {
      const empty = document.createElement('div'); empty.className = 'preview-empty';
      const icon = document.createElement('span'); icon.textContent = '▧'; const label = document.createElement('small'); label.textContent = 'As fotos escolhidas aparecerão aqui'; empty.append(icon, label); preview.append(empty);
    }
    files.forEach((file, index) => {
      const card = document.createElement('div'); card.className = 'photo-thumb';
      let url = urls.get(file); if (!url) { url = URL.createObjectURL(file); urls.set(file, url); }
      const image = document.createElement('img'); image.src = url; image.alt = `Foto ${index + 1} do canhoto`;
      const remove = document.createElement('button'); remove.type = 'button'; remove.textContent = '×'; remove.setAttribute('aria-label', `Remover foto ${index + 1}`); remove.disabled = busy; remove.addEventListener('click', () => { const old = files.splice(index, 1)[0]; URL.revokeObjectURL(urls.get(old)); urls.delete(old); render(); });
      card.append(image, remove); preview.append(card);
    });
    document.querySelector('#photoCount').textContent = `${files.length} ${files.length === 1 ? 'foto adicionada' : 'fotos adicionadas'} · até ${limit} imagens`;
    upload.disabled = busy || !files.length; clear.disabled = busy || !files.length;
    document.querySelector('#addPhoto').disabled = busy || files.length >= limit;
    document.querySelector('#cameraTitle').textContent = files.length >= limit ? 'Limite de fotos atingido' : 'Toque para abrir a câmera';
  }
  function addPhoto(file) {
    if (!file) return;
    error.textContent = '';
    if (!file.type.startsWith('image/')) { error.textContent = 'Escolha uma imagem da câmera.'; return; }
    if (file.size > maxBytes) { error.textContent = 'A imagem ultrapassa o limite de 12 MB.'; return; }
    if (files.length >= limit) { error.textContent = `O lote aceita até ${limit} fotos.`; return; }
    files.push(file); render();
  }
  input.addEventListener('change', () => { addPhoto(input.files && input.files[0]); input.value = ''; });
  document.querySelector('#addPhoto').addEventListener('click', () => input.click());
  document.querySelector('#clearPhotos').addEventListener('click', () => { for (const url of urls.values()) URL.revokeObjectURL(url); urls.clear(); files.length = 0; error.textContent = ''; render(); });
  document.querySelector('.camera-target').addEventListener('click', () => { if (!busy && files.length < limit) input.click(); });
  upload.addEventListener('click', async () => {
    if (busy || !files.length) return;
    busy = true; error.textContent = ''; status.textContent = 'Enviando para o computador e aguardando análise da agente…'; render();
    const form = new FormData(); files.forEach((file, index) => form.append('arquivo', file, file.name || `canhoto-${index + 1}.jpg`));
    try {
      const response = await fetch('/relatorio', {method: 'POST', body: form, headers: {'X-Canhotos-Local': '1', 'Accept': 'application/zip'}});
      if (!response.ok) {
        const messages = {403: 'Acesso bloqueado. Verifique se os dois dispositivos estão na mesma rede local.', 413: 'O lote é muito grande.', 415: 'Formato de imagem não aceito.', 422: 'Imagem inválida ou resolução incompatível.', 502: 'A agente não conseguiu concluir. Tente novamente.', 503: 'Configure a Tess no computador antes de processar.', 504: 'A agente demorou demais. Tente novamente.'};
        throw new Error(messages[response.status] || `Falha no envio (${response.status}).`);
      }
      const counts = response.headers.get('X-Canhotos-Total') || '0';
      const blob = await response.blob(); const url = URL.createObjectURL(blob); const link = document.createElement('a'); link.href = url; link.download = 'relatorios_canhotos.zip'; document.body.append(link); link.click(); link.remove(); setTimeout(() => URL.revokeObjectURL(url), 30000);
      for (const url of urls.values()) URL.revokeObjectURL(url); urls.clear(); files.length = 0; render(); status.textContent = `Envio concluído: ${counts} canhoto(s) analisado(s). O pacote de relatórios foi baixado; as revisões estão salvas no painel do computador.`;
    } catch (err) { status.textContent = ''; error.textContent = err.message || 'Falha de conexão com o painel local.'; }
    finally { busy = false; render(); }
  });
  render();
})();
