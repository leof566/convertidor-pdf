
/* global mammoth, pdfjsLib, Tesseract, JSZip */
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
    try {
      const arrayBuffer = await file.arrayBuffer();
      const { value: html } = await mammoth.convertToHtml({ arrayBuffer }, {
        styleMap: [
          'p[style-name=\'Title\'] => h1:fresh',
          'p[style-name=\'Subtitle\'] => h2:fresh',
          'b => strong',
          'i => em'
        ]
      });

      const container = document.getElementById('render');
      container.innerHTML = '<div id="docx-html" style="width:794px; padding:24px; background:#fff; color:#000; font-family:Arial, sans-serif; font-size:12pt; line-height:1.4;">'+html+'</div>';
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
        html2canvas: { scale: 1.2, useCORS: true }
      });
    } catch (err) {
      console.error(err);
      alert('No se pudo convertir. Detalle en consola.');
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
        fullText += strings.join(' ') + '\n\n';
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
    // Build a minimal DOCX (WordprocessingML) with plain paragraphs using JSZip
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

    // Split text into paragraphs
    const paragraphs = text.split(/\n+/).map(line => {
      const safe = escapeXml(line);
      return `<w:p><w:r><w:t xml:space="preserve">${safe}</w:t></w:r></w:p>`;
    }).join('');

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
      xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
      xmlns:o="urn:schemas-microsoft-com:office:office"
      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
      xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
      xmlns:v="urn:schemas-microsoft-com:vml"
      xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:w10="urn:schemas-microsoft-com:office:word"
      xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
      xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
      xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk"
      xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
      mc:Ignorable="w14 wp14">
      <w:body>
        ${paragraphs}
        <w:sectPr>
          <w:pgSz w:w="11906" w:h="16838"/>
          <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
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
  const captured = [];
  let stream = null;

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
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(video, 0, 0, w, h);
    canvas.toBlob(b => {
      captured.push(b);
      pagesCount.textContent = captured.length + ' páginas capturadas';
    }, 'image/jpeg', 0.92);
  });

  btnFinishPdf.addEventListener('click', async () => {
    if (!captured.length) return alert('No hay páginas capturadas.');
    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({ unit:'pt', format:'a4', compress:true });
    const pageW = pdf.internal.pageSize.getWidth();
    const pageH = pdf.internal.pageSize.getHeight();

    for (let i=0;i<captured.length;i++){
      const imgUrl = URL.createObjectURL(captured[i]);
      const img = await loadImage(imgUrl);
      const dims = fitContain(img.width, img.height, pageW-40, pageH-40);
      if (i>0) pdf.addPage();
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
    const lang = ocrLang.value; // 'spa' or 'eng'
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
