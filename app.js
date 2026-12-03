const $ = (id) => document.getElementById(id);
const allowed = new Set('pdf hwp hwpx hml xlsx xls csv ods docx txt md json png jpg jpeg webp gif bmp'.split(' '));
const spreadsheets = new Set(['xlsx', 'xls', 'csv', 'ods']);
const hangul = new Set(['hwp', 'hwpx', 'hml']);
const images = new Set(['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp']);
const files = [];
let active = null, model = null, page = 0, pages = 1, mode = 'page', zoom = 1, fit = true;
let openSequence = 0, renderSequence = 0, currentSheet = 0, sheetRange = null, pageText = '', toastTimer;
let config = {layout: 'auto', theme: 'light', fontSize: 18, defaultMode: 'page'};
try { config = {...config, ...JSON.parse(localStorage.getItem('moaview-settings') || '{}')}; } catch {}
const scripts = new Map();
const extension = (name) => name.split('.').pop().toLowerCase();
const sizeLabel = (size) => size > 1048576 ? `${(size / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(size / 1024))} KB`;
const tick = () => new Promise(resolve => setTimeout(resolve, 0));
function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}
function toast(message) {
  clearTimeout(toastTimer); $('toast').textContent = message; $('toast').hidden = false;
  toastTimer = setTimeout(() => $('toast').hidden = true, 5000);
}
function busy(message) { $('busy').hidden = !message; $('busy-text').textContent = message || ''; }
function notice(message) { $('notice').textContent = message; $('notice').hidden = !message; }
function loadScript(name) {
  if (!scripts.has(name)) scripts.set(name, new Promise((resolve, reject) => {
    const script = document.createElement('script'); script.src = ({'xlsx.full.min.js':'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js','mammoth.browser.min.js':'https://cdn.jsdelivr.net/npm/mammoth@1.11.0/mammoth.browser.min.js'})[name];
    script.onload = resolve; script.onerror = () => { scripts.delete(name); reject(new Error('보기 기능을 불러오지 못했습니다. 인터넷 연결을 확인한 후 다시 파일을 열어주세요.')); };
    document.head.append(script);
  }));
  return scripts.get(name);
}
let pdfPromise, hwpPromise;
async function pdfEngine() {
  if (!pdfPromise) pdfPromise = import('https://cdn.jsdelivr.net/npm/pdfjs-dist@5.6.205/legacy/build/pdf.min.mjs').then(lib => {
    lib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@5.6.205/legacy/build/pdf.worker.min.mjs'; return lib;
  }).catch(error => { pdfPromise = null; throw error; });
  return pdfPromise;
}
async function hwpEngine() {
  if (!hwpPromise) hwpPromise = (async () => {
    const lib = await import('https://cdn.jsdelivr.net/npm/@rhwp/core@0.9.1/rhwp.js');
    const context = document.createElement('canvas').getContext('2d');
    globalThis.measureTextWidth = (font, text) => { context.font = font; return context.measureText(text).width; };
    await lib.default({module_or_path: 'https://cdn.jsdelivr.net/npm/@rhwp/core@0.9.1/rhwp_bg.wasm'});
    return lib;
  })().catch(error => { hwpPromise = null; throw error; });
  return hwpPromise;
}
function applyConfig() {
  document.body.classList.remove('layout-mobile', 'layout-tablet', 'layout-desktop');
  if (config.layout !== 'auto') document.body.classList.add(`layout-${config.layout}`);
  document.body.dataset.theme = config.theme === 'system' ? (matchMedia('(prefers-color-scheme:dark)').matches ? 'dark' : 'light') : config.theme;
  document.documentElement.style.setProperty('--read-size', `${config.fontSize}px`);
  $('layout-select').value = config.layout; $('theme-select').value = config.theme;
  $('default-mode').value = config.defaultMode; $('font-size').value = config.fontSize; $('font-value').textContent = `${config.fontSize}px`;
  $('device-label').textContent = innerWidth <= 800 ? '휴대폰 · 터치에 맞춘 화면' : innerWidth <= 1100 ? '태블릿 · 넓은 화면' : 'PC · 넓은 화면';
  try {localStorage.setItem('moaview-settings', JSON.stringify(config));} catch {}
}
applyConfig();
matchMedia('(prefers-color-scheme:dark)').addEventListener('change', applyConfig);
function closeMenu() { $('sidebar').classList.remove('visible'); $('shade').hidden = true; }
$('menu-button').onclick = () => { $('sidebar').classList.toggle('visible'); $('shade').hidden = !$('sidebar').classList.contains('visible'); };
$('shade').onclick = closeMenu;
$('settings-button').onclick = () => $('settings').showModal();
for (const [id, key] of [['layout-select', 'layout'], ['theme-select', 'theme'], ['default-mode', 'defaultMode'], ['font-size', 'fontSize']]) {
  $(id).addEventListener('input', () => { config[key] = key === 'fontSize' ? Number($(id).value) : $(id).value; applyConfig(); if (model) render(); });
}
for (const dialog of document.querySelectorAll('dialog')) dialog.addEventListener('click', event => {if (event.target === dialog) {const r = dialog.getBoundingClientRect();if (event.clientX < r.left || event.clientX > r.right || event.clientY < r.top || event.clientY > r.bottom) dialog.close();}});
for (const button of document.querySelectorAll('.open-file')) button.onclick = (event) => {event.stopPropagation(); $('file-input').click();};
$('dropzone').onclick = () => $('file-input').click();
$('dropzone').onkeydown = (event) => { if (['Enter', ' '].includes(event.key) && event.target === $('dropzone')) {event.preventDefault();$('file-input').click();} };
$('file-input').onchange = async () => {const selected = [...$('file-input').files];$('file-input').value = ''; await addFiles(selected);};
for (const eventName of ['dragenter','dragover']) document.addEventListener(eventName, event => {event.preventDefault();$('dropzone').classList.add('drag');});
document.addEventListener('dragleave', event => {if (!event.relatedTarget) $('dropzone').classList.remove('drag');});
document.addEventListener('drop', event => {event.preventDefault();$('dropzone').classList.remove('drag');addFiles([...event.dataTransfer.files]);});
async function addFiles(selected) {
  let first;
  for (const file of selected) {
    if (!allowed.has(extension(file.name))) {toast(`${file.name} · 지원하지 않는 파일 형식입니다.`);continue;}
    if (file.size > 60 * 1024 * 1024) {toast(`${file.name} · 파일당 60MB까지 열 수 있습니다.`);continue;}
    if (files.length >= 12 || files.reduce((sum, item) => sum + item.file.size, 0) + file.size > 180 * 1024 * 1024) {toast('열린 파일을 닫은 후 추가해주세요. 최대 12개, 총 180MB까지 열 수 있습니다.');break;}
    const item = {id: crypto.randomUUID(), file};files.push(item);if (!first) first = item;
  }
  updateFileList(); if (first) await openFile(first);
}
function updateFileList() {
  $('file-count').textContent = files.length; $('file-list').replaceChildren();
  if (!files.length) $('file-list').append(el('p','empty-list','선택한 파일이 여기에 표시됩니다.'));
  for (const item of files) {
    const ext = extension(item.file.name), button = el('button', `file-item${item === active ? ' selected' : ''}`);
    const badge = el('span', `file-badge ${ext}`, hangul.has(ext) ? '한글' : ext.toUpperCase());
    const name = el('span','file-name',item.file.name);name.append(el('small','',sizeLabel(item.file.size)));
    button.append(badge, name);button.title = item.file.name;button.onclick = () => openFile(item);$('file-list').append(button);
  }
}
function dispose(value) {if (!value) return;try {value.pdf?.destroy(); value.hwp?.free(); if (value.url) URL.revokeObjectURL(value.url);} catch {}}
function resetControls() {
  $('sheet-tabs').hidden = true; $('sheet-tabs').replaceChildren();$('search-form').hidden = true;$('search-result').textContent = '';$('search-input').value = '';notice('');
}
async function openFile(item) {
  const sequence = ++openSequence; ++renderSequence;
  dispose(model);model = null;active = item;page = 0;currentSheet = 0;zoom = 1;fit = true;mode = config.defaultMode;
  resetControls();closeMenu();updateFileList();$('home').hidden = true;$('viewer').hidden = false;$('content').replaceChildren();
  const ext = extension(item.file.name);$('document-name').textContent = item.file.name;$('header-name').textContent = item.file.name;
  $('font-picker').hidden = !hangul.has(ext);
  $('type-badge').className = `file-badge ${ext}`;$('type-badge').textContent = hangul.has(ext) ? '한글' : ext.toUpperCase();
  $('document-info').textContent = `${ext.toUpperCase()} 문서 · ${sizeLabel(item.file.size)}`;
  busy(hangul.has(ext) ? '한글 문서 엔진을 준비하는 중입니다…' : '문서를 여는 중입니다…');
  let next;
  try {
    const buffer = await item.file.arrayBuffer(); if (sequence !== openSequence) return;
    if (ext === 'pdf') {
      const lib = await pdfEngine(); if (sequence !== openSequence) return;
      const task = lib.getDocument({data: new Uint8Array(buffer), cMapUrl: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@5.6.205/cmaps/',cMapPacked:true,standardFontDataUrl:'https://cdn.jsdelivr.net/npm/pdfjs-dist@5.6.205/standard_fonts/',wasmUrl:'https://cdn.jsdelivr.net/npm/pdfjs-dist@5.6.205/wasm/',isEvalSupported:false});
      task.onPassword = (updatePassword) => {const password = prompt('이 PDF의 암호를 입력해주세요.');if (password === null) task.destroy();else updatePassword(password);};
      next = {type:'pdf', pdf:await task.promise};
    } else if (hangul.has(ext)) {
      const lib = await hwpEngine(); if (sequence !== openSequence) return;busy('한글 문서의 페이지를 구성하고 있습니다…');await tick();
      next = {type:'hwp', hwp:new lib.HwpDocument(new Uint8Array(buffer))};
    } else if (spreadsheets.has(ext)) {
      await loadScript('xlsx.full.min.js');if (sequence !== openSequence) return;await tick();
      const input = ext === 'csv' ? decodeText(buffer) : buffer;
      const workbook = XLSX.read(input, {type:ext === 'csv' ? 'string' : 'array',cellDates:true,cellStyles:false});
      if (!workbook.SheetNames.length) throw new Error('표시할 시트가 없습니다.');
      next = {type:'sheet', workbook};
    } else if (ext === 'docx') {
      await loadScript('mammoth.browser.min.js');if (sequence !== openSequence) return;
      const result = await mammoth.convertToHtml({arrayBuffer:buffer});
      next = {type:'docx', html:DOMPurify.sanitize(result.value, {USE_PROFILES:{html:true},FORBID_TAGS:['style','input','form','iframe','object','embed']})};mode = 'read';
    } else if (images.has(ext)) {
      const url = URL.createObjectURL(item.file), image = new Image();
      try {image.src = url;await image.decode();} catch(error) {URL.revokeObjectURL(url);throw error;}
      next = {type:'image', url, width:image.naturalWidth, height:image.naturalHeight};mode = 'page';
    } else {next = {type:'text', text:decodeText(buffer)};mode = 'read';}
    if (sequence !== openSequence) {dispose(next);return;}
    model = next;
    if (model.type === 'sheet') setSheet(0);
    else {pages = model.pdf?.numPages || model.hwp?.pageCount() || 1; if (pages < 1) throw new Error('표시할 페이지가 없습니다.'); await render();}
  } catch(error) {
    if (sequence !== openSequence) {dispose(next);return;}
    console.error(error);dispose(next);model = null;
    const box = el('div','error-box');box.append(el('h2','','문서를 열지 못했습니다.'),el('p','',error.message || '파일 형식이나 암호 설정을 확인해주세요.'));
    box.append(el('p','','암호·배포용 한글 문서 또는 손상된 파일은 지원이 제한됩니다. 다른 파일을 선택해 주세요.'));
    const retry = el('button','primary','다시 열기');retry.onclick = () => openFile(item);box.append(retry);$('content').className = '';$('content').style.width = '100%';$('content').replaceChildren(box);
  } finally {if (sequence === openSequence) busy('');}
}
function decodeText(buffer) {
  try {return new TextDecoder('utf-8', {fatal:true}).decode(buffer);} catch {return new TextDecoder('euc-kr').decode(buffer);}
}
function setSheet(index) {
  if (!model || model.type !== 'sheet') return;
  currentSheet = index;page = 0;
  const workbook = model.workbook, sheet = workbook.Sheets[workbook.SheetNames[index]];
  sheetRange = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
  sheetRange.originalEnd = {...sheetRange.e};
  sheetRange.e.r = Math.min(sheetRange.e.r, sheetRange.s.r + 99999);
  sheetRange.e.c = Math.min(sheetRange.e.c, sheetRange.s.c + 199);
  pages = Math.max(1, Math.ceil((sheetRange.e.r - sheetRange.s.r + 1) / 100));
  $('sheet-tabs').hidden = false;$('sheet-tabs').replaceChildren();
  workbook.SheetNames.forEach((name,i) => {const button = el('button',i === index ? 'active' : '',name);button.onclick = () => setSheet(i);$('sheet-tabs').append(button);});
  render();
}
function syncControls() {
  $('page-mode').classList.toggle('active',mode === 'page');$('read-mode').classList.toggle('active',mode === 'read');
  $('page-mode').disabled = ['docx','text'].includes(model.type);$('read-mode').disabled = model.type === 'image';
  $('read-mode').textContent = model.type === 'sheet' ? '행별 읽기' : '읽기 모드';
  $('page-mode').textContent = model.type === 'sheet' ? '표 보기' : '페이지 보기';
  $('zoom-in').disabled = mode === 'read';$('zoom-out').disabled = mode === 'read';$('fit-button').disabled = mode === 'read';
  $('page-number').value = page + 1;$('page-number').max = pages;$('page-total').textContent = `/ ${pages}`;
  $('prev-page').disabled = page <= 0;$('next-page').disabled = page >= pages - 1;
  $('navigation-info').textContent = model.type === 'sheet' ? '100행씩 표시' : mode === 'read' ? '글자 크기는 보기 설정에서' : '좌우로 밀어 페이지 이동';
  $('search-toggle').disabled = model.type === 'image';
}
function availableWidth() {const css = getComputedStyle($('stage'));return Math.max(120,$('stage').clientWidth - parseFloat(css.paddingLeft) - parseFloat(css.paddingRight));}
function displayScale(width, height) {
  if (!fit) return zoom;
  const stage = $('stage'), css = getComputedStyle(stage);
  const availableHeight = stage.clientHeight - parseFloat(css.paddingTop) - parseFloat(css.paddingBottom);
  const widthScale = availableWidth() / width;
  const heightScale = matchMedia('(orientation: portrait)').matches && availableHeight > 0
    ? availableHeight / height : Infinity;
  return Math.min(1.35, widthScale, heightScale);
}
function makeSheet(width,height) {
  const scale = displayScale(width, height), sheet = el('div','page-sheet');
  sheet.style.width = `${Math.round(width * scale)}px`;sheet.style.height = `${Math.round(height * scale)}px`;
  zoom = scale;$('zoom-label').textContent = `${Math.round(scale * 100)}%`;$('fit-button').textContent = fit ? '화면 맞춤' : '너비 맞춤';
  return {sheet,scale};
}
async function render() {
  if (!model) return;
  const sequence = ++renderSequence, current = model, currentPage = page, currentMode = mode;
  syncControls();pageStage.classList.toggle('page-swipe', fit && mode === 'page' && ['pdf','hwp'].includes(current.type));$('search-result').textContent = '';pageText = '';
  const content = $('content'); content.className = '';content.style.width = 'max-content';content.replaceChildren();
  try {
    if (current.type === 'pdf') {
      notice(currentMode === 'read' ? '텍스트 중심 보기입니다. 스캔 문서는 페이지 보기에서 확인해주세요.' : '');
      const pdfPage = await current.pdf.getPage(currentPage + 1);if (sequence !== renderSequence) return;
      const text = await pdfPage.getTextContent();if (sequence !== renderSequence) return;
      pageText = text.items.map(item => (item.str || '') + (item.hasEOL ? '\n' : ' ')).join('');
      if (currentMode === 'read') showReading(pageText.trim() || '이 페이지에서 읽을 수 있는 텍스트를 찾지 못했습니다. 페이지 보기로 전환해주세요.');
      else {
        const base = pdfPage.getViewport({scale:1});const {sheet,scale} = makeSheet(base.width,base.height);const canvas = document.createElement('canvas');
        const ratio = Math.min(devicePixelRatio || 1,2,Math.sqrt(4000000/(base.width*base.height*scale*scale)),4096/(Math.max(base.width,base.height)*scale));
        const viewport = pdfPage.getViewport({scale:scale*ratio});canvas.width = Math.ceil(viewport.width);canvas.height = Math.ceil(viewport.height);
        sheet.append(canvas);content.append(sheet);await pdfPage.render({canvasContext:canvas.getContext('2d'),viewport}).promise;
      }
    } else if (current.type === 'hwp') {
      notice('기기에 없는 글꼴은 대체됩니다. 원본 글꼴 파일이 있으면 ‘문서 글꼴 추가’에서 적용할 수 있습니다.');
      await tick();if (sequence !== renderSequence) return;
      pageText = hwpPageText(current.hwp, currentPage);
      if (currentMode === 'read') showReading(pageText || '이 페이지에 표시할 텍스트가 없습니다. 페이지 보기에서 확인해주세요.');
      else {
        const raw = current.hwp.renderPageSvg(currentPage);
        const wrapper = document.createElement('div');wrapper.innerHTML = DOMPurify.sanitize(raw, {USE_PROFILES:{svg:true,svgFilters:true},ADD_TAGS:['style'],FORBID_TAGS:['script','foreignObject']});
        const svg = wrapper.querySelector('svg');if (!svg) throw new Error('페이지를 그리지 못했습니다. 읽기 모드를 사용해주세요.');
        const viewBox = svg.getAttribute('viewBox')?.split(/[ ,]+/).map(Number);
        const width = viewBox?.[2] || parseFloat(svg.getAttribute('width')) || 794;
        const height = viewBox?.[3] || parseFloat(svg.getAttribute('height')) || 1123;
        const {sheet} = makeSheet(width,height);svg.setAttribute('viewBox',`0 0 ${width} ${height}`);sheet.append(svg);content.append(sheet);
      }
    } else if (current.type === 'sheet') renderGrid();
    else if (current.type === 'docx') {
      notice('본문·표·이미지 중심으로 표시합니다. 원본의 페이지 배치와 차이가 있을 수 있습니다.');
      content.className = 'reading rich';content.style.width = `${availableWidth()}px`;content.innerHTML = current.html;
      for (const link of content.querySelectorAll('a')) {link.target = '_blank';link.rel = 'noopener noreferrer';}
      pageText = content.textContent;
    } else if (current.type === 'text') {notice('');pageText = current.text;showReading(pageText);}
    else if (current.type === 'image') {notice('');const {sheet} = makeSheet(current.width,current.height);const image = new Image();image.alt = active.file.name;image.src = current.url;sheet.append(image);content.append(sheet);}
    if (sequence !== renderSequence) return;
    $('stage').scrollTop = 0;
    if (fit && currentMode === 'page' && content.querySelector('.page-sheet')) {
      const sheet = content.querySelector('.page-sheet');
      const padding = getComputedStyle($('stage'));
      const innerHeight = $('stage').clientHeight - parseFloat(padding.paddingTop) - parseFloat(padding.paddingBottom);
      if (sheet.offsetHeight > innerHeight && innerHeight > 0 && matchMedia('(orientation: portrait)').matches) {
        sheet.style.width = (sheet.offsetWidth * innerHeight / sheet.offsetHeight) + 'px';
        sheet.style.height = innerHeight + 'px';
      }
    }
    if (currentMode === 'read') {$('zoom-label').textContent = '글자';$('fit-button').textContent = '보기 설정';}
  } catch(error) {
    if (sequence !== renderSequence) return;console.error(error);
    content.className = 'error-box';content.style.width = '100%';content.replaceChildren(el('h2','','이 페이지를 표시하지 못했습니다.'),el('p','',error.message || '다른 페이지 또는 읽기 모드를 선택해주세요.'));
  }
}
function hwpPageText(doc, index) {
  const runs = JSON.parse(doc.getPageTextLayout(index)).runs || [];
  const ordered = runs.filter(run => (run.displayText ?? run.text).trim()).sort((a,b) => Math.abs(a.y-b.y) < 2 ? a.x-b.x : a.y-b.y);
  let result = '', previous;
  for (const run of ordered) {
    const text = run.displayText ?? run.text;
    if (previous) {
      if (Math.abs(run.y-previous.y) >= 2) result += '\n';
      else if (run.cellIdx !== previous.cellIdx || run.x > previous.x + previous.w + 3) result += '   ';
    }
    result += text; previous = run;
  }
  return result || doc.getPageText(index);
}
function showReading(text) {$('content').className = 'reading';$('content').style.width = `${availableWidth()}px`;$('content').textContent = text;}
function renderGrid() {
  const sheet = model.workbook.Sheets[model.workbook.SheetNames[currentSheet]], range = sheetRange;
  const start = range.s.r + page * 100, end = Math.min(range.e.r,start+99), content = $('content');
  let message = '수식은 저장된 계산 결과를 표시합니다. 차트·매크로·수식 재계산은 지원하지 않습니다.';
  if (range.e.r !== range.originalEnd.r || range.e.c !== range.originalEnd.c) message += ' 큰 시트는 처음 100,000행 · 200열까지만 표시합니다.';
  notice(message);
  const valueAt = (r,c) => {const cell = sheet[XLSX.utils.encode_cell({r,c})];return cell ? (cell.w ?? XLSX.utils.format_cell(cell) ?? '') : '';};
  const text = [];
  if (mode === 'read') {
    content.className = 'sheet-cards';content.style.width = `${availableWidth()}px`;
    for (let r = start;r <= end;r++) {
      const card = el('article','sheet-card'), fields = el('dl');let nonempty = false;card.append(el('strong','',`${r+1}행`));
      for (let c=range.s.c;c<=range.e.c;c++) {const value=valueAt(r,c);text.push(value);if(!value)continue;nonempty=true;fields.append(el('dt','',XLSX.utils.encode_col(c)),el('dd','',value));}
      if (nonempty) {card.append(fields);content.append(card);}
    }
    if (!content.children.length) content.append(el('div','error-box','이 범위에는 입력된 셀이 없습니다.'));
  } else {
    const table=el('table','grid'), head=el('thead'), row=el('tr');row.append(el('th','rownum',''));
    for(let c=range.s.c;c<=range.e.c;c++)row.append(el('th','',XLSX.utils.encode_col(c)));head.append(row);table.append(head);
    const body=el('tbody'), covered=new Set(), mergeStarts=new Map();
    for(const merge of sheet['!merges']||[]) {
      const rs=Math.max(start,merge.s.r),re=Math.min(end,merge.e.r),cs=Math.max(range.s.c,merge.s.c),ce=Math.min(range.e.c,merge.e.c);
      if(rs>re||cs>ce)continue;
      mergeStarts.set(`${rs},${cs}`,{rows:re-rs+1,cols:ce-cs+1,source:merge.s});
      for(let r=rs;r<=re;r++)for(let c=cs;c<=ce;c++)if(r!==rs||c!==cs)covered.add(`${r},${c}`);
    }
    for(let r=start;r<=end;r++) {
      const tr=el('tr');tr.append(el('th','rownum',String(r+1)));
      for(let c=range.s.c;c<=range.e.c;c++) {
        if(covered.has(`${r},${c}`))continue;const merge=mergeStarts.get(`${r},${c}`),source=merge?.source||{r,c};
        const cell=sheet[XLSX.utils.encode_cell(source)],value=valueAt(source.r,source.c),td=el('td',cell?.t==='n'?'number':'',value);text.push(value);
        if(merge){td.rowSpan=merge.rows;td.colSpan=merge.cols;}tr.append(td);
      }body.append(tr);
    }
    table.append(body);table.style.fontSize=`${14*(fit?1:zoom)}px`;content.append(table);$('zoom-label').textContent=`${Math.round((fit?1:zoom)*100)}%`;
    $('fit-button').textContent='기본 크기';
  }
  pageText=text.join('\n');$('navigation-info').textContent=`${start+1}–${end+1}행 / ${range.e.r+1}행`;
}
function goToPage(next) {if (!model)return;const value=Math.max(0,Math.min(pages-1,Math.floor(next)));if(!Number.isFinite(value))return;page=value;render();}
$('prev-page').onclick=()=>goToPage(page-1);$('next-page').onclick=()=>goToPage(page+1);$('page-number').onchange=()=>goToPage(Number($('page-number').value)-1);
$('page-mode').onclick=()=>{mode='page';render();};$('read-mode').onclick=()=>{mode='read';render();};
$('zoom-in').onclick=()=>{fit=false;zoom=Math.min(4,zoom*1.25);render();};$('zoom-out').onclick=()=>{fit=false;zoom=Math.max(.2,zoom/1.25);render();};$('fit-button').onclick=()=>{fit=true;zoom=1;render();};
$('download-button').onclick=()=>{if(!active)return;const url=URL.createObjectURL(active.file),a=el('a');a.href=url;a.download=active.file.name;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);};
$('close-button').onclick=()=>{
  if(!active)return;const index=files.indexOf(active);files.splice(index,1);++openSequence;++renderSequence;dispose(model);model=null;active=null;busy('');
  if(files.length)openFile(files[Math.min(index,files.length-1)]);else{$('viewer').hidden=true;$('home').hidden=false;$('header-name').textContent='문서 뷰어';$('content').replaceChildren();updateFileList();}
};
$('search-toggle').onclick=()=>{$('search-form').hidden=!$('search-form').hidden;if(!$('search-form').hidden)$('search-input').focus();};
$('search-form').onsubmit=async(event)=>{
  event.preventDefault();const query=$('search-input').value.trim();if(!query||!model)return;
  if(model.type!=='image'&&mode!=='read'){mode='read';await render();}
  if(!model)return;const content=$('content');for(const mark of [...content.querySelectorAll('mark')])mark.replaceWith(document.createTextNode(mark.textContent));content.normalize();
  const nodes=[],walker=document.createTreeWalker(content,NodeFilter.SHOW_TEXT);let node;
  while(node=walker.nextNode())nodes.push(node);
  let count=0;const lower=query.toLocaleLowerCase();
  for(const node of nodes){const text=node.textContent,value=text.toLocaleLowerCase();let at=value.indexOf(lower),start=0;if(at<0)continue;const fragment=document.createDocumentFragment();
    while(at>=0){fragment.append(document.createTextNode(text.slice(start,at)),el('mark','',text.slice(at,at+query.length)));count++;start=at+query.length;at=value.indexOf(lower,start);}fragment.append(document.createTextNode(text.slice(start)));node.replaceWith(fragment);}
  $('search-result').textContent=count?`${count}개 찾음`:'일치하는 글자가 없습니다';content.querySelector('mark')?.scrollIntoView({block:'center',behavior:'smooth'});
};
let resizeTimer;new ResizeObserver(()=>{clearTimeout(resizeTimer);resizeTimer=setTimeout(()=>{applyConfig();if(model&&(fit||mode==='read'))render();},180);}).observe($('stage'));
for(const button of document.querySelectorAll('[data-demo]'))button.onclick=async()=>{
  try{busy('샘플을 불러오는 중입니다…');const ext=button.dataset.demo,response=await fetch(`samples/demo.${ext}`);if(!response.ok)throw new Error('샘플 파일을 불러오지 못했습니다.');const blob=await response.blob();await addFiles([new File([blob],`${ext==='pdf'?'서비스_소개서':ext==='xlsx'?'프로젝트_현황':'견적서_샘플'}.${ext}`)]);}catch(error){busy('');toast(error.message);}
};

async function receiveSharedFiles() {
  const url = new URL(location.href);
  const id = url.searchParams.get('shared');
  if (!id) return;
  url.searchParams.delete('shared');
  history.replaceState(null, '', url);
  try {
    if (!/^[a-f0-9-]{36}$/.test(id)) throw new Error('Invalid share');
    const inbox = await caches.open('moaview-shared-files-v1');
    const key = new URL('shared/' + id, location.href);
    const response = await inbox.match(key);
    if (!response) throw new Error('Missing share');
    await inbox.delete(key);
    await addFiles((await response.formData()).getAll('documents'));
  } catch {
    toast('공유 파일을 열지 못했습니다. 기기에 저장한 다음 파일 선택으로 열어주세요.');
  }
}
if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('./sw.js').catch(console.warn);
  receiveSharedFiles();
}

const fullscreenButton = $('fullscreen-toggle');
const viewer = $('viewer');
function setFullscreenView(enabled) {
  viewer.classList.toggle('fullscreen-view', enabled);
  fullscreenButton.textContent = enabled ? '전체 화면 닫기' : '전체 화면';
  fullscreenButton.setAttribute('aria-pressed', String(enabled));
}
async function exitFullscreenView() {
  setFullscreenView(false);
  if (document.fullscreenElement === viewer) await document.exitFullscreen();
}
fullscreenButton.addEventListener('click', async () => {
  if (viewer.classList.contains('fullscreen-view')) {
    await exitFullscreenView();
    return;
  }
  setFullscreenView(true);
  if (viewer.requestFullscreen) {
    try { await viewer.requestFullscreen(); } catch { /* Keep the screen-filling layout. */ }
  }
});
document.addEventListener('fullscreenchange', () => {
  if (!document.fullscreenElement) setFullscreenView(false);
});
document.addEventListener('keydown', event => {
  if (event.key === 'Escape' && viewer.classList.contains('fullscreen-view')) exitFullscreenView();
});

const documentFonts = new Map();
$('font-picker').onclick = () => $('document-font-input').click();
$('document-font-input').onchange = async event => {
  const file = event.target.files[0];
  event.target.value = '';
  if (!file) return;
  const family = prompt('한글 문서에 표시된 글꼴 이름을 입력하세요. 예: 맑은 고딕', file.name.replace(/\.[^.]+$/, ''))?.trim();
  if (!family) return;
  if (file.size > 25 * 1048576) {
    toast('글꼴 파일은 25MB까지 추가할 수 있습니다.');
    return;
  }
  try {
    const font = await new FontFace(family, await file.arrayBuffer()).load();
    if (documentFonts.has(family)) document.fonts.delete(documentFonts.get(family));
    document.fonts.add(font);
    documentFonts.set(family, font);
    const item = active;
    if (item && hangul.has(extension(item.file.name))) {
      const previousPage = page, previousMode = mode, previousZoom = zoom, previousFit = fit;
      await openFile(item);
      if (active === item && model?.type === 'hwp') {
        mode = previousMode; zoom = previousZoom; fit = previousFit;
        goToPage(previousPage);
      }
    }
    toast(family + ' 글꼴을 이 세션에 추가했습니다.');
  } catch {
    toast('글꼴을 불러오지 못했습니다. TTF, OTF, WOFF, WOFF2 파일을 확인해주세요.');
  }
};

const pageStage = $('stage');
let pageSwipe = null;
pageStage.addEventListener('touchstart', event => {
  pageSwipe = null;
  if (!model || !['pdf', 'hwp'].includes(model.type) || mode !== 'page' || !fit || pages < 2 || event.touches.length !== 1) return;
  const touch = event.touches[0];
  pageSwipe = {x: touch.clientX, y: touch.clientY};
}, {passive: true});
pageStage.addEventListener('touchcancel', () => { pageSwipe = null; });
pageStage.addEventListener('touchend', event => {
  if (!pageSwipe) return;
  const start = pageSwipe;
  pageSwipe = null;
  const touch = event.changedTouches[0];
  if (!touch || event.touches.length || !fit || mode !== 'page') return;
  const dx = touch.clientX - start.x, dy = touch.clientY - start.y;
  if (Math.abs(dx) < 55 || Math.abs(dx) < Math.abs(dy) * 1.5) return;
  const next = page + (dx < 0 ? 1 : -1);
  if (next >= 0 && next < pages) goToPage(next);
}, {passive: true});
