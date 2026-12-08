function draftDateParagraph(root) {
  const pattern = /^날짜[:：]\d{4}년\d{0,2}월\d{0,2}일$/;
  const candidates = [...root.querySelectorAll('p')].filter(p =>
    pattern.test(p.textContent.replace(/[\s\u200b\ufeff]/g, '')));
  const known = candidates.find(p => p.id === 'se_08ecca6a-51c0-4226-98f4-50ee32176cfe');
  if (known) return known;
  if (candidates.length === 1) return candidates[0];
  throw Error('날짜 위치를 하나로 확정할 수 없습니다.');
}

function setDraftTitle(title) {
  const subject = window.txtTitle || window.ASPxClientControl?.GetControlCollection()?.GetByName('txtTitle');
  const input = document.querySelector('#txtTitle_I') || subject?.GetInputElement?.();
  if (!input || input.disabled || input.readOnly)
    throw Error('기안 제목 입력칸을 찾지 못했습니다. 새 기안 또는 수정 화면을 확인하세요.');
  if (input.maxLength >= 0 && title.length > input.maxLength)
    throw Error('기안 제목이 입력 한도를 초과합니다.');
  subject?.SetValue?.(title);
  if (input.value !== title) input.value=title;
  for (const type of ['input','change']) input.dispatchEvent(new Event(type,{bubbles:true}));
  input.blur();
}

async function editDocument({dateLabel, repair, work, extra=[], title, apply, mapping, verifyVisible=false}) {
  const editor = window.se;
  const subject = window.txtTitle || window.ASPxClientControl?.GetControlCollection()?.GetByName('txtTitle');
  const titleInput = document.querySelector('#txtTitle_I') || subject?.GetInputElement?.();
  if (!editor || typeof editor.getPublishingHtml !== 'function')
    throw new Error('잡스타 본문 편집기를 찾을 수 없습니다.');
  if (!titleInput || titleInput.disabled || titleInput.readOnly)
    throw new Error('편집 가능한 잡스타 제목 입력칸을 찾을 수 없습니다.');
  if (titleInput.maxLength >= 0 && title.length > titleInput.maxLength)
    throw new Error('스프레드시트 제목이 잡스타 입력 한도('+titleInput.maxLength+'자)를 초과합니다.');

  function targets(html) {
    const doc = typeof html==='string' ? new DOMParser().parseFromString(html, 'text/html') : {body:html};
    const root=doc.body;
    if (mapping) {
      const [date,...body] = templateMapper().resolve(mapping,doc.body);
      return {doc,date,body};
    }
    const label = text => text.replace(/[\s■]/g, '');
    const only = (items, name) => {
      if (items.length !== 1) throw new Error(name+' 위치를 하나로 확정할 수 없습니다.');
      return items[0];
    };
    const date = draftDateParagraph(root);
    const cellAt = selector => root.querySelector(selector)?.closest('td');
    let repair = cellAt('p[id="se_cc3666e8-8bb2-441c-b623-ac889de9a45f"],span[id="se_74989a4c-80ba-46dd-83e7-f8661ede902c"]');
    let work = cellAt('p[id="se_6028d302-19cf-468a-9504-4752e5b7e1c9"],span[id="se_e6a5830a-5410-47e4-994b-21913a8772b0"]');
    if (!repair) {
      const repairLabel = only([...root.querySelectorAll('td')].filter(td => label(td.textContent)==='보수내용'), '보수내용');
      repair = repairLabel.nextElementSibling;
    }
    if (!work) {
      const heading = only([...root.querySelectorAll('p')].filter(p =>
        /^업무내용및슈퍼비[전젼]$/.test(label(p.textContent))), '업무내용 및 슈퍼비전');
      const table = [...root.querySelectorAll('table')].find(t =>
        (heading.compareDocumentPosition(t) & Node.DOCUMENT_POSITION_FOLLOWING) && !t.contains(heading));
      work = table?.rows.length === 1 && table.rows[0].cells.length === 1 ? table.rows[0].cells[0] : null;
    }
    if (repair?.tagName !== 'TD' || work?.tagName !== 'TD' ||
        repair.contains(work) || work.contains(repair) || repair.contains(date) || work.contains(date))
      throw new Error('본문 입력 칸을 확정할 수 없습니다.');
    return {doc,date,body:[repair,work]};
  }
  function setParagraph(p, value) {
    const span = p.querySelector('span') || p.ownerDocument.createElement('span');
    span.textContent = value || '\u00a0';
    p.replaceChildren(span);
  }
  function setCell(cell,value) {
    const template = cell.querySelector('p');
    const lines = value.replace(/\r\n?/g,'\n').split('\n').map((line,index) => {
      const p = template?.cloneNode(true) || cell.ownerDocument.createElement('p');
      if (index>0) p.removeAttribute('id');
      p.style.marginTop = '0';
      p.style.marginBottom = '0';
      setParagraph(p,line);
      if (index>0) p.firstElementChild.removeAttribute('id');
      return p;
    });
    cell.replaceChildren(...lines);
  }
  const fields = targets(editor.getPublishingHtml());
  const values=[repair,work,...extra];
  if (values.slice(fields.body.length).some(value=>value.trim()))
    throw Error('저장된 내용을 모두 넣을 수 있도록 입력 위치를 다시 지정하세요.');
  if (!apply) {
    const normalized = text => text.replace(/\u00a0/g,' ').trim();
    const cellText = cell => [...cell.querySelectorAll('p')].map(p=>normalized(p.textContent)).join('\n');
    const normalizeLines = value => value.replace(/\r\n?/g,'\n').split('\n').map(normalized).join('\n');
    const visible = verifyVisible ? targets(draftEditorRoot()) : fields;
    const check = predicate => predicate(fields) && predicate(visible);
    return {
      title: titleInput.value === title && (typeof subject?.GetValue !== 'function' || subject.GetValue() === title),
      date: check(f=>normalized(f.date.textContent) === '날짜 : '+dateLabel),
      body: check(f=>f.body.every((cell,i)=>cellText(cell)===normalizeLines(values[i]||'')))
    };
  }
  setParagraph(fields.date,'날짜 : '+dateLabel);
  fields.body.forEach((cell,i)=>setCell(cell,values[i]||''));
  const html = fields.doc.body.innerHTML;
  const body = editor.getAPIModels?.('.se-contents')?.[0];
  if (typeof body?.setHTML === 'function') await body.setHTML(html);
  else if (typeof editor.openHTML === 'function') await editor.openHTML(html);
  else throw new Error('이 버전의 잡스타 본문 편집기에서 HTML 입력 기능을 찾을 수 없습니다.');

  setDraftTitle(title);
}

function draftEditorRoot() {
  const root = document.querySelector('#new_synapEditor .se-contents') ||
               document.querySelector('#synapEditor + .se .se-contents');
  if (!root) throw Error('화면에 표시되는 본문 편집기를 찾을 수 없습니다.');
  return root;
}

// Use table coordinates that survive text changes and do not depend on Synap's generated IDs.
function templateMapper() {
  const root = draftEditorRoot();
  const name = document.querySelector('#lbl양식이름')?.textContent?.trim();
  if (!root || !name || !window.se?.getPublishingHtml)
    throw Error('가운데에서 편집 가능한 기안 양식을 먼저 열어 주세요.');
  const tables = parent => [...parent.querySelectorAll('table')];
  const shape = parent => tables(parent).map(table => [...table.rows].map(row =>
    [...row.cells].map(cell => [cell.tagName,cell.rowSpan,cell.colSpan])));
  const exportDoc = () => new DOMParser().parseFromString(window.se.getPublishingHtml(),'text/html').body;
  const exported = exportDoc();
  const structure = JSON.stringify(shape(exported));
  const key = JSON.stringify([name, structure]);
  function removeMark(badge) {
    badge.jobstarStopTracking?.();
    badge.remove();
  }
  function clearMarks() {
    document.querySelectorAll('[data-jobstar-position]').forEach(removeMark);
  }
  function mark(address, number, previous=false) {
    const node=locate(root,address);
    if (!node) return;
    const old=document.querySelector('[data-jobstar-position="'+number+'"]');
    if (old) removeMark(old);
    const badge=document.createElement('span');
    badge.dataset.jobstarPosition=String(number);
    badge.textContent=number<=20 ? String.fromCodePoint(0x2460+number-1) : String(number);
    badge.style.cssText='position:fixed;z-index:2147483647;pointer-events:none;background:#155e55;color:white;border-radius:50%;width:25px;height:25px;display:grid;place-items:center;font:700 16px sans-serif';
    if (previous) badge.style.opacity='0.65';
    const place=()=>{
      const rect=node.getBoundingClientRect();
      const visible=node.isConnected && rect.right>0 && rect.bottom>0 &&
        rect.top<window.innerHeight && rect.left<window.innerWidth;
      badge.style.visibility=visible?'visible':'hidden';
      badge.style.top=Math.max(0,rect.top)+'px';
      badge.style.left=Math.max(0,rect.left)+'px';
    };
    badge.jobstarStopTracking=()=>{
      window.removeEventListener('scroll',place,true);
      window.removeEventListener('resize',place);
    };
    document.body.append(badge);
    window.addEventListener('scroll',place,true);
    window.addEventListener('resize',place);
    place();
  }
  function locate(parent, address) {
    const [kind,a,b,c,paragraph] = address;
    if (kind==='p') return [...parent.querySelectorAll('p')].filter(p=>!p.closest('td,th'))[a] || null;
    const cell=tables(parent)[a]?.rows[b]?.cells[c];
    if (!cell) return null;
    if (kind==='cell') return cell.tagName==='TD' ? cell : null;
    if (kind==='cell-p') return [...cell.querySelectorAll('p')].filter(p=>p.closest('td,th')===cell)[paragraph] || null;
    return null;
  }
  function addressFor(target, field) {
    const cell=target.closest('td,th');
    const p=target.closest('p');
    if (!root.contains(target)) return null;
    if (field==='date' && !p) return null;
    if (!cell) {
      if (field!=='date') return null;
      const index=[...root.querySelectorAll('p')].filter(p=>!p.closest('td,th')).indexOf(p);
      return index<0 ? null : ['p',index];
    }
    if (cell.tagName!=='TD') return null;
    const table=cell.closest('table');
    const i=tables(root).indexOf(table);
    if (i<0 || cell.parentElement.rowIndex<0 || cell.cellIndex<0) return null;
    const base=[i,cell.parentElement.rowIndex,cell.cellIndex];
    if (field==='date') {
      const index=[...cell.querySelectorAll('p')].filter(p=>p.closest('td,th')===cell).indexOf(p);
      return index<0 ? null : ['cell-p',...base,index];
    }
    return ['cell',...base];
  }
  function resolve(map,parent=exported) {
    if (!map || map.key!==key || !Array.isArray(map.positions) || (map.positions.length<2 || map.positions.length>30))
      throw Error('현재 양식의 입력 위치를 먼저 지정하세요.');
    if (JSON.stringify(shape(parent))!==structure) throw Error('표 구조가 변경되어 기존 입력 위치를 확인할 수 없습니다.');
    const nodes=map.positions.map(address=>Array.isArray(address)?locate(parent,address):null);
    if (nodes.some(node=>!node) || nodes.some((node,i)=>nodes.some((other,j)=>i!==j && node.contains(other))))
      throw Error('입력 칸이 겹치거나 양식이 변경됐습니다. 위치를 다시 지정하세요.');
    return nodes;
  }
  function pick(field) {
    if (JSON.stringify(shape(root))!==structure)
      throw Error('화면의 표와 저장용 표 구조가 달라 안전하게 지정할 수 없습니다.');
    return new Promise((resolve,reject) => {
      const timeout=setTimeout(()=>finish(null),20000);
      const onKey=event=>{if(event.key==='Escape') finish(null);};
      const onClick=event=>{
        if (!event.isTrusted || !(event.target instanceof Element) || !root.contains(event.target)) return;
        const address=addressFor(event.target,field);
        if (!address || !locate(exported,address)) return;
        event.preventDefault(); event.stopImmediatePropagation();
        finish(address);
      };
      const finish=address=>{
        clearTimeout(timeout);
        document.removeEventListener('click',onClick,true);
        document.removeEventListener('keydown',onKey,true);
        if (address) resolve(address);
        else reject(Error('입력 위치 선택을 취소했습니다.'));
      };
      document.addEventListener('click',onClick,true);
      document.addEventListener('keydown',onKey,true);
    });
  }
  function leftLabel(address) {
    const cell=locate(root,address);
    const text=cell?.previousElementSibling?.textContent?.replace(/[\s\u200b]+/g,' ').trim() || '';
    return /[가-힣]/.test(text) ? text.slice(0,80) : '';
  }
  return {key,name,resolve,pick,mark,clearMarks,leftLabel};
}


async function applyAndVerifyDraft(entry, isCurrent, delayMs=0, timeoutMs=30000, intervalMs=250) {
  if (!isCurrent()) throw Error('처리할 기안 화면이 바뀌었습니다.');
  let timer;
  try {
    await Promise.race([
      editDocument({...entry,apply:true}),
      new Promise((_,reject)=>{ timer=setTimeout(()=>reject(Error('본문 편집기가 제시간에 응답하지 않았습니다.')),timeoutMs); })
    ]);
  } finally { clearTimeout(timer); }

  if (delayMs>0) await new Promise(resolve=>setTimeout(resolve,delayMs));
  const started=Date.now();
  const labels={title:'상신 제목',date:'날짜',body:'본문 입력칸'};
  let missing=Object.values(labels);
  let lastError='';
  while (true) {
    if (!isCurrent()) throw Error('대입 중에 기안 화면이 바뀌었습니다.');
    try {
      const verified=await editDocument({...entry,apply:false,verifyVisible:true});
      missing=Object.keys(labels).filter(field=>!verified[field]).map(field=>labels[field]);
      lastError='';
      if (missing.length===0) return;
    } catch (error) { lastError=error?.message || String(error); }
    const remaining=timeoutMs-(Date.now()-started);
    if (remaining<=0) break;
    await new Promise(resolve=>setTimeout(resolve,Math.min(intervalMs,remaining)));
  }
  throw Error('대입 확인 시간이 지났습니다. '+(lastError || '미확인 항목: '+missing.join(', ')));
}
