const form = document.querySelector('#converter');
const input = document.querySelector('#pdf-file');
const dropZone = document.querySelector('#drop-zone');
const formats = form.querySelector('fieldset');
const formatInfo = document.querySelector('#format-info');
const button = document.querySelector('#convert');
const progress = document.querySelector('#progress');
const status = document.querySelector('#status');

const pdfBase = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@5.4.624/';
const descriptions = {
  docx: 'Texte modifiable. Les images et la mise en page d’origine ne sont pas reprises.',
  pptx: 'Une image par page pour conserver son apparence, avec les scans et les illustrations.',
  txt: 'Texte brut en UTF-8 pour le Bloc-notes et les autres éditeurs de texte.',
};

let file;
let busy = false;
let pptxLibrary;

function announce(message, error = false) {
  status.textContent = message;
  status.classList.toggle('error', error);
}

function selectFile(candidate) {
  file = candidate && /\.pdf$/i.test(candidate.name) ? candidate : undefined;
  button.disabled = !file;
  if (file) {
    announce(`PDF sélectionné : ${file.name}`);
  } else {
    input.value = '';
    announce(candidate ? 'Choisissez un fichier avec l’extension .pdf.' : '', Boolean(candidate));
  }
}

input.addEventListener('change', () => selectFile(input.files[0]));
formats.addEventListener('change', () => {
  formatInfo.textContent = descriptions[form.elements.format.value];
});
dropZone.addEventListener('dragover', (event) => {
  event.preventDefault();
  if (!busy) dropZone.classList.add('is-over');
});
dropZone.addEventListener('dragleave', (event) => {
  if (!dropZone.contains(event.relatedTarget)) dropZone.classList.remove('is-over');
});
dropZone.addEventListener('drop', (event) => {
  event.preventDefault();
  dropZone.classList.remove('is-over');
  if (busy || !event.dataTransfer.files.length) return;
  if (event.dataTransfer.files.length !== 1) {
    announce('Déposez un seul PDF à la fois.', true);
    return;
  }
  input.files = event.dataTransfer.files;
  selectFile(input.files[0]);
});

async function visitPages(pdf, visit) {
  progress.max = pdf.numPages;
  progress.value = 0;
  progress.hidden = false;
  for (let number = 1; number <= pdf.numPages; number++) {
    announce(`Traitement de la page ${number} sur ${pdf.numPages}…`);
    const page = await pdf.getPage(number);
    try {
      await visit(page);
    } finally {
      page.cleanup();
    }
    progress.value = number;
  }
}

function download(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30_000);
}

async function exportText(pdf, format, filename) {
  const pages = [];
  await visitPages(pdf, async (page) => {
    const { items } = await page.getTextContent();
    const text = items.filter((item) => 'str' in item)
      .map(({ str, hasEOL }) => str + (hasEOL ? '\n' : '')).join('').trim();
    pages.push(text);
  });
  if (!pages.some(Boolean)) {
    throw new Error('Ce PDF ne contient aucun texte extractible. Pour un scan, choisissez PowerPoint.');
  }

  if (format === 'txt') {
    const text = pages.join('\n\n').replace(/\r?\n/g, '\r\n');
    download(new Blob([text], { type: 'text/plain;charset=utf-8' }), filename);
  } else {
    const { Document, Paragraph, Packer } = await import(
      'https://cdn.jsdelivr.net/npm/docx@9.5.1/+esm'
    ).catch(() => { throw new Error('Impossible de charger l’export Word. Vérifiez votre connexion.'); });
    const children = pages.flatMap((page, index) => page.split('\n').map((line, lineIndex) => (
      new Paragraph({ text: line, pageBreakBefore: index > 0 && lineIndex === 0 })
    )));
    download(await Packer.toBlob(new Document({ sections: [{ children }] })), filename);
  }
  return pages.filter((page) => !page).length;
}

function loadPowerPoint() {
  pptxLibrary ??= new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://cdn.jsdelivr.net/npm/pptxgenjs@4.0.1/dist/pptxgen.bundle.js';
    script.onload = () => {
      if (typeof globalThis.PptxGenJS === 'function') resolve(globalThis.PptxGenJS);
      else reject(new Error('Impossible d’initialiser l’export PowerPoint.'));
    };
    script.onerror = () => {
      script.remove();
      reject(new Error('Impossible de charger l’export PowerPoint. Vérifiez votre connexion.'));
    };
    document.head.append(script);
  }).catch((error) => {
    pptxLibrary = undefined;
    throw error;
  });
  return pptxLibrary;
}

async function exportSlides(pdf, filename) {
  const PptxGenJS = await loadPowerPoint();
  const presentation = new PptxGenJS();
  const width = 13.333333;
  const height = 7.5;
  presentation.defineLayout({ name: 'PDF', width, height });
  presentation.layout = 'PDF';
  const canvas = document.createElement('canvas');
  try {
    await visitPages(pdf, async (page) => {
      const original = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: 1800 / Math.max(original.width, original.height) });
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      await page.render({ canvas, viewport, background: '#ffffff' }).promise;
      const fit = Math.min(width / viewport.width, height / viewport.height);
      const w = viewport.width * fit;
      const h = viewport.height * fit;
      presentation.addSlide().addImage({ data: canvas.toDataURL('image/jpeg', 0.92), x: (width - w) / 2, y: (height - h) / 2, w, h });
    });
    await presentation.writeFile({ fileName: filename });
  } finally {
    canvas.width = canvas.height = 0;
  }
}

function setBusy(value) {
  busy = value;
  form.setAttribute('aria-busy', String(value));
  input.disabled = formats.disabled = value;
  button.disabled = value || !file;
  button.textContent = value ? 'Conversion en cours…' : 'Convertir et télécharger';
  if (!value) progress.hidden = true;
}

form.addEventListener('submit', async (event) => {
  event.preventDefault();
  if (busy || !file) return;
  const format = form.elements.format.value;
  const filename = `${file.name.slice(0, -4) || 'document'}.${format}`;
  let task;
  setBusy(true);
  announce('Ouverture du PDF…');
  try {
    const pdfjs = await import(`${pdfBase}build/pdf.min.mjs`).catch(() => {
      throw new Error('Impossible de charger le lecteur PDF. Vérifiez votre connexion.');
    });
    pdfjs.GlobalWorkerOptions.workerSrc = `${pdfBase}build/pdf.worker.min.mjs`;
    task = pdfjs.getDocument({
      data: await file.arrayBuffer(),
      cMapUrl: `${pdfBase}cmaps/`,
      cMapPacked: true,
      standardFontDataUrl: `${pdfBase}standard_fonts/`,
      wasmUrl: `${pdfBase}wasm/`,
      isEvalSupported: false,
    });
    const pdf = await task.promise;
    let emptyPages = 0;
    if (format === 'pptx') await exportSlides(pdf, filename);
    else emptyPages = await exportText(pdf, format, filename);
    announce(`Téléchargement lancé : ${filename}${emptyPages ? ` (${emptyPages} page(s) sans texte extractible)` : ''}.`);
  } catch (error) {
    const messages = {
      PasswordException: 'Ce PDF est protégé. Ouvrez une copie sans mot de passe.',
      InvalidPDFException: 'Ce fichier PDF est illisible. Essayez une autre copie.',
    };
    announce(messages[error.name] ?? error.message ?? 'La conversion a échoué.', true);
  } finally {
    try {
      await task?.destroy();
    } finally {
      setBusy(false);
    }
  }
});
