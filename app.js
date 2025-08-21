
/* global mammoth, pdfjsLib, Tesseract, JSZip, html2canvas */
(() => {
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => document.querySelectorAll(sel);

  // Tabs
  $$('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      $$('.tab-btn').forEach(b=>b.classList.remove('active'));
      btn.classList.add('active');
      const id = btn.dataset.tab;
      $$('.section').forEach(s=>s.classList.remove('active'));
      $('#'+id).classList.add('active');
    });
  });

  // ---- CONVERTIR ----
  const docxInput = $('#docxInput');
  const pdfInput  = $('#pdfInput');
  const autoInput = $('#autoInput');
  const autoActions = $('#autoActions');

  $('#btnDocxToPdf').addEventListener('click', async () => {
    if (!docxInput.files.length) return alert('Selecciona un archivo .docx');
    await docxToPdf(docxInput.files[0]);
  });

  $('#btnPdfToDocx').addEventListener('click', async () => {
    if (!pdfInput.files.length) return alert('Selecciona un archivo .pdf');
    await pdfToDocx(pdfInput.files[0]);
  });

  autoInput.addEventListener('change', () => {
    autoActions.innerHTML = '';
    const f = autoInput.files[0];
    if (!f) return;
    const ext = f.name.toLowerCase().split('.').pop();
    if (ext === 'docx') {
      const b1 = makeButton('Convertir DOCX→PDF', 'primary', () => docxToPdf(f));
      autoActions.appendChild(b1);
    } else if (ext === 'pdf') {
      const b2 = makeButton('Convertir PDF→DOCX', 'primary', () => pdfToDocx(f));
      autoActions.appendChild(b2);
    } else {
      autoActions.innerHTML = '<span class="badge">Tipo no soportado</span>';
    }
  });

  function makeButton(label, cls, fn) {
    const b = document.createElement('button');
    b.className = cls;
    b.textContent = label;
    b.addEventListener('click', fn);
    return b;
  }

  async function docxToPdf(file) {
    if (!window.jspdf || !window.jspdf.jsPDF) throw new Error('jsPDF no está disponible');
    if (typeof html2canvas === 'undefined') throw new Error('Falta html2canvas (no se cargó el script)');
    try {
      const arrayBuffer = await file.arrayBuffer();
      const { value: html } = await mammoth.convertToHtml({ arrayBuffer }, {
        styleMap: [
          'p[style-name=\"Title\"] => h1:fresh',
          'p[style-name=\"Subtitle\"] => h2:fresh',
          'b => strong',
          'i => em'
        ]
      });

      const container = document.getElementById('render');
      container.innerHTML = '<div id=\"docx-html\" style=\"width:794px; padding:24px; background:#fff; color:#000; font-family:Arial, sans-serif; font-size:12pt; line-height:1.4;\">'+html+'</div>';
      container.classList.remove('hidden');

      const { jsPDF } = window.jspdf;
      const pdf = new jsPDF({ unit: 'pt', format: 'a4' });
      await pdf.html(document.getElementById('docx-html'), {
        callback: function (doc) {
          const out = doc.output('blob');
          downloadBlob(out, replaceExt(file.name, 'pdf'));
          container.classList.add('hidden');
        },
        margin: [24,24,24,24],
        autoPaging: 'text',
        html2canvas: { scale: 1.2, useCORS: true, logging: false }
      });
    } catch (err) {
      console.error(err);
      alert('No se pudo convertir el DOCX a PDF. Verifica que el archivo sea .docx válido. Revisa la consola para detalles.');
    }
  }

  async function pdfToDocx(file) {
    try {
      const arrayBuffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
      let fullText = '';
      for (let i=1;i<=pdf.numPages;i++){
        const page = await pdf.getPage(i);
        const content = await page.getTextContent();
        const strings = content.items.map(it => it.str);
        fullText += strings.join(' ') + '\\n\\n';
      }
      const docxBlob = await buildDocxFromText(fullText.trim() || '(Documento sin texto)');
      downloadBlob(docxBlob, replaceExt(file.name, 'docx'));
    } catch (err) {
      console.error(err);
      alert('No se pudo convertir el PDF a DOCX. Detalle en consola.');
    }
  }

  function replaceExt(filename, newExt){
    const i = filename.lastIndexOf('.');
    return (i>=0 ? filename.slice(0,i) : filename) + '.' + newExt;
  }

  function downloadBlob(blob, filename){
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  async function buildDocxFromText(text){
    const zip = new JSZip();

    const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>`;

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
    </Types>`;

    const paragraphs = text.split(/\n+/).map(line => {
      const safe = escapeXml(line);
      return `<w:p><w:r><w:t xml:space="preserve">${safe}</w:t></w:r></w:p>`;
    }).join('');

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        ${paragraphs}
        <w:sectPr>
          <w:pgSz w:w="11906" w:h="16838"/>
          <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
        </w:sectPr>
      </w:body>
    </w:document>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:name w:val="Normal"/>
        <w:qFormat/>
        <w:rPr>
          <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
          <w:sz w:val="22"/>
        </w:rPr>
      </w:style>
    </w:styles>`;

    zip.folder('_rels').file('.rels', rels);
    zip.file('[Content_Types].xml', contentTypes);
    const word = zip.folder('word');
    word.file('document.xml', documentXml);
    word.file('styles.xml', stylesXml);

    const blob = await zip.generateAsync({ type: 'blob' });
    return blob;
  }

  function escapeXml(unsafe) {
    return unsafe.replace(/[<>&'"]/g, function (c) {
      switch (c) {
        case '<': return '&lt;';
        case '>': return '&gt;';
        case '&': return '&amp;';
        case "'": return '&apos;';
        case '"': return '&quot;';
      }
    });
  }

  // ---- ESCANEAR → PDF ----
  const video = $('#preview');
  const btnStartCam = $('#btnStartCam');
  const btnCapture = $('#btnCapture');
  const btnFinishPdf = $('#btnFinishPdf');
  const btnStopCam = $('#btnStopCam');
  const pagesCount = $('#pagesCount');
  const pageSizeSel = $('#pageSize');
  const bright = $('#bright');
  const contrast = $('#contrast');

  const captured = [];
  let stream = null;

  function pageAspect(name){
    switch(name){
      case 'A4': return 210/297;
      case 'Legal': return 216/356;
      case 'Letter': return 216/279;
      default: return 210/297;
    }
  }

  function cropToAspect(sourceCanvas, targetAspect){
    const sw = sourceCanvas.width, sh = sourceCanvas.height;
    const sourceAspect = sw / sh;
    let sx=0, sy=0, cw=sw, ch=sh;
    if (sourceAspect > targetAspect){
      cw = Math.round(sh * targetAspect);
      sx = Math.round((sw - cw)/2);
    } else {
      ch = Math.round(sw / targetAspect);
      sy = Math.round((sh - ch)/2);
    }
    const out = document.createElement('canvas');
    out.width = cw; out.height = ch;
    const ctx = out.getContext('2d');
    ctx.drawImage(sourceCanvas, sx, sy, cw, ch, 0, 0, cw, ch);
    return out;
  }

  btnStartCam.addEventListener('click', async () => {
    try {
      stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment' } });
      video.srcObject = stream;
      btnCapture.disabled = false;
      btnFinishPdf.disabled = false;
      btnStopCam.disabled = false;
    } catch(e) {
      alert('No se pudo acceder a la cámara');
    }
  });

  btnCapture.addEventListener('click', () => {
    if (!stream) return;
    const track = stream.getVideoTracks()[0];
    const settings = track.getSettings();
    const w = settings.width || 1280;
    const h = settings.height || 720;
    const raw = document.createElement('canvas');
    raw.width = w;
    raw.height = h;
    const rctx = raw.getContext('2d');
    const b = parseInt(bright.value || '100', 10);
    const c = parseInt(contrast.value || '100', 10);
    rctx.filter = `brightness(${b}%) contrast(${c}%)`;
    rctx.drawImage(video, 0, 0, w, h);
    const aspect = pageAspect(pageSizeSel.value);
    const cropped = cropToAspect(raw, aspect);
    cropped.toBlob(b => {
      captured.push(b);
      pagesCount.textContent = captured.length + ' páginas capturadas';
    }, 'image/jpeg', 0.95);
  });

  btnFinishPdf.addEventListener('click', async () => {
    if (!captured.length) return alert('No hay páginas capturadas.');
    const { jsPDF } = window.jspdf;
    const formatMap = { A4: 'a4', Legal: 'legal', Letter: 'letter' };
    const fmt = formatMap[pageSizeSel.value] || 'a4';
    const pdf = new jsPDF({ unit:'pt', format: fmt, compress:true, orientation: 'portrait' });
    const pageW = pdf.internal.pageSize.getWidth();
    const pageH = pdf.internal.pageSize.getHeight();

    for (let i=0;i<captured.length;i++){
      const imgUrl = URL.createObjectURL(captured[i]);
      const img = await loadImage(imgUrl);
      const margin = 20;
      const availW = pageW - margin*2;
      const availH = pageH - margin*2;
      const dims = fitContain(img.width, img.height, availW, availH);
      if (i>0) pdf.addPage(fmt, 'portrait');
      pdf.addImage(img, 'JPEG', (pageW-dims.w)/2, (pageH-dims.h)/2, dims.w, dims.h, undefined, 'FAST');
      URL.revokeObjectURL(imgUrl);
    }
    const out = pdf.output('blob');
    downloadBlob(out, 'escaner.pdf');
    captured.length = 0;
    pagesCount.textContent = '0 páginas capturadas';
  });

  btnStopCam.addEventListener('click', () => {
    if (stream) {
      stream.getTracks().forEach(t => t.stop());
      stream = null;
      btnCapture.disabled = true;
      btnFinishPdf.disabled = true;
      btnStopCam.disabled = true;
    }
  });

  function loadImage(url){
    return new Promise(res=>{
      const img = new Image();
      img.onload = ()=>res(img);
      img.src = url;
    });
  }
  function fitContain(iw, ih, mw, mh){
    const r = Math.min(mw/iw, mh/ih);
    return { w: iw*r, h: ih*r };
  }

  // ---- OCR ----
  const ocrVideo = $('#ocr-preview');
  const btnStartOCR = $('#btnStartOCR');
  const btnCaptureOCR = $('#btnCaptureOCR');
  const btnStopOCR = $('#btnStopOCR');
  const btnSaveOcrTxt = $('#btnSaveOcrTxt');
  const btnSaveOcrDocx = $('#btnSaveOcrDocx');
  const ocrResult = $('#ocrResult');
  const ocrLang = $('#ocrLang');
  const ocrProgress = $('#ocrProgress');
  const ocrBar = ocrProgress.querySelector('div');
  let ocrStream = null;

  btnStartOCR.addEventListener('click', async () => {
    try {
      ocrStream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment' } });
      ocrVideo.srcObject = ocrStream;
      btnCaptureOCR.disabled = false;
      btnStopOCR.disabled = false;
    } catch(e) {
      alert('No se pudo acceder a la cámara');
    }
  });
  btnStopOCR.addEventListener('click', () => {
    if (ocrStream) {
      ocrStream.getTracks().forEach(t=>t.stop());
      ocrStream = null;
      btnCaptureOCR.disabled = true;
      btnStopOCR.disabled = true;
    }
  });

  btnCaptureOCR.addEventListener('click', async () => {
    if (!ocrStream) return;
    const track = ocrStream.getVideoTracks()[0];
    const settings = track.getSettings();
    const w = settings.width || 1280;
    const h = settings.height || 720;
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(ocrVideo, 0, 0, w, h);
    const dataUrl = canvas.toDataURL('image/jpeg', 0.95);

    ocrProgress.classList.remove('hidden');
    ocrBar.style.width = '10%';
    const lang = ocrLang.value;
    try {
      const worker = await Tesseract.createWorker(lang, 1, {
        logger: m => {
          if (m.status === 'recognizing text' && m.progress) {
            ocrBar.style.width = Math.round(m.progress*100) + '%';
          }
        }
      });
      const res = await worker.recognize(dataUrl);
      ocrResult.value = res.data.text || '';
      await worker.terminate();
      ocrBar.style.width = '100%';
      btnSaveOcrTxt.disabled = false;
      btnSaveOcrDocx.disabled = false;
    } catch (e) {
      console.error(e);
      alert('OCR falló. Revisa la consola.');
    } finally {
      setTimeout(()=>{ ocrProgress.classList.add('hidden'); ocrBar.style.width='0%'; }, 800);
    }
  });

  btnSaveOcrTxt.addEventListener('click', () => {
    const blob = new Blob([ocrResult.value], { type:'text/plain;charset=utf-8' });
    downloadBlob(blob, 'ocr.txt');
  });
  btnSaveOcrDocx.addEventListener('click', async () => {
    const blob = await buildDocxFromText(ocrResult.value || '(sin contenido)');
    downloadBlob(blob, 'ocr.docx');
  });

})();
