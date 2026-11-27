(() => {
  const input = document.getElementById('zipInput');
  const dropZone = document.getElementById('dropZone');
  const chooseButton = document.getElementById('chooseButton');
  const processButton = document.getElementById('processButton');
  const fileName = document.getElementById('fileName');
  const fileSize = document.getElementById('fileSize');
  const status = document.getElementById('status');
  const downloadButton = document.getElementById('downloadButton');

  let selectedFile = null;
  let resultUrl = null;
  const maxBytes = 10 * 1024 * 1024;

  function setStatus(message, kind = '') {
    status.textContent = message;
    status.className = `status ${kind}`.trim();
  }

  function formatSize(bytes) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function setFile(file) {
    if (resultUrl) URL.revokeObjectURL(resultUrl);
    resultUrl = null;
    downloadButton.hidden = true;
    if (!file) {
      selectedFile = null;
      fileName.textContent = 'or drag and drop your ZIP here';
      fileSize.textContent = 'ZIP file only';
      processButton.disabled = true;
      setStatus('');
      return;
    }
    if (!file.name.toLowerCase().endsWith('.zip')) {
      selectedFile = null;
      processButton.disabled = true;
      fileName.textContent = file.name;
      fileSize.textContent = 'Please choose a .zip file.';
      setStatus('Only ZIP files are accepted.', 'error');
      return;
    }
    if (file.size > maxBytes) {
      selectedFile = null;
      processButton.disabled = true;
      fileName.textContent = file.name;
      fileSize.textContent = `${formatSize(file.size)} · maximum 10 MB`;
      setStatus('The selected ZIP is larger than 10 MB.', 'error');
      return;
    }
    selectedFile = file;
    fileName.textContent = file.name;
    fileSize.textContent = `${formatSize(file.size)} · Ready to process`;
    processButton.disabled = false;
    setStatus('');
  }

  chooseButton.addEventListener('click', (event) => {
    event.stopPropagation();
    input.click();
  });
  dropZone.addEventListener('click', (event) => {
    if (event.target !== chooseButton) input.click();
  });
  dropZone.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault(); input.click();
    }
  });
  input.addEventListener('change', () => setFile(input.files && input.files[0]));

  ['dragenter', 'dragover'].forEach((eventName) => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault(); event.stopPropagation(); dropZone.classList.add('dragover');
    });
  });
  ['dragleave', 'drop'].forEach((eventName) => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault(); event.stopPropagation(); dropZone.classList.remove('dragover');
    });
  });
  dropZone.addEventListener('drop', (event) => {
    const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
    setFile(file || null);
  });

  processButton.addEventListener('click', async () => {
    if (!selectedFile) return;
    processButton.disabled = true;
    chooseButton.disabled = true;
    setStatus('Processing PDFs and creating Excel reports…');
    downloadButton.hidden = true;
    const formData = new FormData();
    formData.append('zip_file', selectedFile, selectedFile.name);
    try {
      const response = await fetch('/api/process-zip', { method: 'POST', body: formData });
      if (!response.ok) {
        let message = `Processing failed (${response.status}).`;
        try {
          const body = await response.json();
          if (body.detail) message = body.detail;
        } catch (_) { /* retain fallback */ }
        throw new Error(message);
      }
      const blob = await response.blob();
      resultUrl = URL.createObjectURL(blob);
      downloadButton.href = resultUrl;
      downloadButton.download = 'PDF_Figure_Tag_Excel_Reports.zip';
      downloadButton.hidden = false;

      const processed = response.headers.get('X-PDFs-Processed') || '?';
      const failed = response.headers.get('X-PDFs-Failed') || '0';
      const tags = response.headers.get('X-Figure-Tags') || '?';
      setStatus(`Completed: ${processed} PDF(s), ${tags} Figure tag(s). Failed: ${failed}.`, 'success');
    } catch (error) {
      setStatus(error.message || 'Could not process this ZIP.', 'error');
    } finally {
      processButton.disabled = !selectedFile;
      chooseButton.disabled = false;
    }
  });

  window.addEventListener('beforeunload', () => {
    if (resultUrl) URL.revokeObjectURL(resultUrl);
  });
})();
