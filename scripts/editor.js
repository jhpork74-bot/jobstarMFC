async function editDocument({dateLabel, repair, work, title, apply, mapping}) {
  const editor = window.se;
  const subject = window.txtTitle;
  const titleInput = document.querySelector('#txtTitle_I');
  if (!editor || typeof editor.getPublishingHtml !== 'function')
    throw new Error('잡스타 본문 편집기를 찾을 수 없습니다.');
  if (!titleInput || titleInput.disabled || titleInput.readOnly ||
      typeof subject?.SetValue !== 'function' || typeof subject.GetValue !== 'function')
    throw new Error('편집 가능한 잡스타 제목 입력칸을 찾을 수 없습니다.');
  if (titleInput.maxLength >= 0 && title.length > titleInput.maxLength)
    throw new Error('스프레드시트 제목이 잡스타 입력 한도('+titleInput.maxLength+'자)를 초과합니다.');

  function targets(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    if (mapping) {
      const [date, repair, work] = templateMapper().resolve(mapping,doc.body);
      return {doc,date,repair,work};
    }
    const label = text => text.replace(/[\s■]/g, '');
    const only = (items, name) => {
      if (items.length !== 1) throw new Error(name+' 위치를 하나로 확정할 수 없습니다.');
      return items[0];
    };
    const datePattern = /^\s*날짜\s*[:：]\s*\d{4}\s*년\s*\d{0,2}\s*월\s*\d{0,2}\s*일\s*$/;
    const date = only([...doc.querySelectorAll('p')].filter(p => datePattern.test(p.textContent)), '날짜');
    const repairLabel = only([...doc.querySelectorAll('td')].filter(td => label(td.textContent)==='보수내용'), '보수내용');
    const heading = only([...doc.querySelectorAll('span')].filter(span => label(span.textContent)==='업무내용및슈퍼비젼' && !span.querySelector('span')), '업무내용');
    const workTable = [...doc.querySelectorAll('table')].find(t =>
      (heading.compareDocumentPosition(t) & Node.DOCUMENT_POSITION_FOLLOWING) && !t.contains(heading));
    const work = workTable?.rows.length === 1 && workTable.rows[0].cells.length === 1 ? workTable.rows[0].cells[0] : null;
    if (!repairLabel.nextElementSibling || !work) throw new Error('본문 입력 칸을 확정할 수 없습니다.');
    return {doc,date,repair:repairLabel.nextElementSibling,work};
  }
  function setParagraph(p, value) {
    const span = p.querySelector('span')?.cloneNode(false) || p.ownerDocument.createElement('span');
    span.removeAttribute('id');
    span.textContent = value || '\u00a0';
    p.replaceChildren(span);
  }
  function setCell(cell,value) {
    const template = cell.querySelector('p');
    const lines = value.replace(/\r\n?/g,'\n').split('\n').map(line => {
      const p = template?.cloneNode(true) || cell.ownerDocument.createElement('p');
      p.removeAttribute('id');
      setParagraph(p,line);
      return p;
    });
    cell.replaceChildren(...lines);
  }
  const fields = targets(editor.getPublishingHtml());
  if (!apply) {
    const normalized = text => text.replace(/\u00a0/g,' ').trim();
    const cellText = cell => [...cell.querySelectorAll('p')].map(p=>normalized(p.textContent)).join('\n');
    const normalizeLines = value => value.replace(/\r\n?/g,'\n').split('\n').map(normalized).join('\n');
    return {
      title: subject.GetValue() === title && titleInput.value === title,
      date: normalized(fields.date.textContent) === '날짜 : '+dateLabel,
      repair: cellText(fields.repair) === normalizeLines(repair),
      work: cellText(fields.work) === normalizeLines(work)
    };
  }
  setParagraph(fields.date,'날짜 : '+dateLabel);
  setCell(fields.repair,repair);
  setCell(fields.work,work);
  const html = fields.doc.body.innerHTML;
  const body = editor.getAPIModels?.('.se-contents')?.[0];
  if (typeof body?.setHTML === 'function') await body.setHTML(html);
  else if (typeof editor.openHTML === 'function') await editor.openHTML(html);
  else throw new Error('이 버전의 잡스타 본문 편집기에서 HTML 입력 기능을 찾을 수 없습니다.');

  subject.SetValue(title);
  if (titleInput.value !== title) titleInput.value = title;
  for (const type of ['input','change']) titleInput.dispatchEvent(new Event(type,{bubbles:true}));
  titleInput.blur();
}

// Use table coordinates that survive text changes and do not depend on Synap's generated IDs.
function templateMapper() {
  const root = document.querySelector('#new_synapEditor .se-contents') ||
               document.querySelector('#synapEditor + .se .se-contents');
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
  function clearMarks() { document.querySelectorAll('[data-jobstar-position]').forEach(node=>node.remove()); }
  function mark(address, number) {
    const node=locate(root,address);
    if (!node) return;
    const rect=node.getBoundingClientRect();
    const badge=document.createElement('span');
    badge.dataset.jobstarPosition=String(number);
    badge.textContent=['①','②','③'][number-1];
    badge.style.cssText='position:fixed;z-index:2147483647;pointer-events:none;background:#155e55;color:white;border-radius:12px;padding:2px 5px;font:700 16px sans-serif';
    badge.style.top=Math.max(0,rect.top)+'px';
    badge.style.left=Math.max(0,rect.left)+'px';
    document.body.append(badge);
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
    if (!map || map.key!==key || !Array.isArray(map.positions) || map.positions.length!==3)
      throw Error('현재 양식의 입력 위치를 먼저 지정하세요.');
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
  return {key,name,resolve,pick,mark,clearMarks};
}
