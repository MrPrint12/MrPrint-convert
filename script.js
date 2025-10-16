pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js';

const fileInput = document.getElementById('fileInput');
const chooseBtn = document.getElementById('chooseBtn');
const clearBtn = document.getElementById('clearBtn');
const dropArea = document.getElementById('dropArea');
const status = document.getElementById('status');
const preview = document.getElementById('preview');
const convertBtn = document.getElementById('convertBtn');
const downloadLink = document.getElementById('downloadLink');

let currentFile = null;

chooseBtn.addEventListener('click', ()=>fileInput.click());
clearBtn.addEventListener('click', clearAll);
fileInput.addEventListener('change', (e)=>handleFiles(e.target.files));

['dragenter','dragover'].forEach(evt=>{
  dropArea.addEventListener(evt,(e)=>{e.preventDefault();dropArea.style.borderColor='#82b0ff'});
});
['dragleave','drop'].forEach(evt=>{
  dropArea.addEventListener(evt,(e)=>{e.preventDefault();dropArea.style.borderColor='#aac8ff'});
});
dropArea.addEventListener('drop',(e)=>{
  const dt = e.dataTransfer;
  if(dt && dt.files) handleFiles(dt.files);
});

function handleFiles(files){
  if(!files || files.length===0) return;
  const f = files[0];
  if(f.type !== 'application/pdf'){alert('Por favor escolha um ficheiro PDF.');return}
  currentFile = f;
  status.textContent = f.name + ' — ' + formatBytes(f.size);
  preview.style.display = 'block';
  preview.textContent = 'Preparado para converter: ' + f.name;
  convertBtn.disabled = false;
  downloadLink.style.display = 'none';
}

function clearAll(){
  currentFile = null;
  fileInput.value = '';
  status.textContent = 'Nenhum ficheiro selecionado';
  preview.style.display = 'none';
  convertBtn.disabled = true;
  downloadLink.style.display = 'none';
}

convertBtn.addEventListener('click', ()=>{
  if(!currentFile) return alert('Selecione um PDF primeiro.');
  convertBtn.disabled = true;
  convertBtn.textContent = 'A processar...';
  extractTextFromPDF(currentFile).then(pagesText=>{
    buildDocx(pagesText).then(url=>{
      downloadLink.href = url;
      downloadLink.download = (currentFile.name.replace(/\.pdf$/i,'') || 'document') + '.docx';
      downloadLink.style.display = 'inline-flex';
      convertBtn.disabled = false;
      convertBtn.textContent = 'Converter';
      preview.textContent = 'Conversão concluída — clique em Baixar DOCX.';
    }).catch(err=>{
      console.error(err);alert('Erro ao gerar DOCX: '+err.message);
      convertBtn.disabled = false; convertBtn.textContent = 'Converter';
    })
  }).catch(err=>{
    console.error(err);alert('Erro ao ler PDF: '+err.message);
    convertBtn.disabled=false;convertBtn.textContent='Converter'
  })
});

async function extractTextFromPDF(file){
  const arrayBuffer = await file.arrayBuffer();
  const loadingTask = pdfjsLib.getDocument({data: arrayBuffer});
  const pdf = await loadingTask.promise;
  const numPages = pdf.numPages;
  preview.textContent = `Lendo PDF — ${numPages} páginas...`;
  const pages = [];
  for(let i=1;i<=numPages;i++){
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    const strings = content.items.map(i=>i.str);
    const text = strings.join(' ').replace(/\s+/g,' ').trim();
    pages.push(text || '\n');
    preview.textContent = `Lendo PDF — página ${i} de ${numPages}`;
    await new Promise(r=>setTimeout(r,20));
  }
  return pages;
}

async function buildDocx(pagesText){
  const { Document, Packer, Paragraph, TextRun, PageBreak } = window.docx;
  const children = [];
  pagesText.forEach((ptext, idx)=>{
    const para = new Paragraph({children:[new TextRun({text:ptext})]});
    children.push(para);
    if(idx < pagesText.length-1) children.push(new Paragraph({children:[new PageBreak()]}));
  });
  const doc = new Document({sections:[{properties:{},children}]});
  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  return url;
}

function formatBytes(bytes, decimals = 2) {
  if (bytes === 0) return '0 Bytes';
  const k = 1024;
  const dm = decimals < 0 ? 0 : decimals;
  const sizes = ['Bytes', 'KB', 'MB', 'GB', 'TB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(dm)) + ' ' + sizes[i];
}