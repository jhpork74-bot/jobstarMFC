/** PC 연결 전용. 기존 Code.gs와 Index.html은 그대로 둡니다. */
function jobstarPcRequest(request) {
  try {
    const key = PropertiesService.getScriptProperties().getProperty('JOBSTAR_PC_KEY');
    if (!key || !/^[0-9a-f]{64}$/.test(key)) return {ok:false, code:'KEY_NOT_CONFIGURED'};
    if (!request || typeof request.key !== 'string' || request.key.length !== key.length)
      return {ok:false, code:'UNAUTHORIZED'};
    let difference = 0;
    for (let i = 0; i < key.length; i++) difference |= key.charCodeAt(i) ^ request.key.charCodeAt(i);
    if (difference) return {ok:false, code:'UNAUTHORIZED'};
    if (['dailyNext','dailyClaim','dailyBind','dailyAck','dailyGet','dailyBegin','dailyEnd'].includes(request.action))
      return locked_(function () { return dailyPc_(request); });
    if (request.action !== 'next' && request.action !== 'status') return {ok:false, code:'BAD_ACTION'};
    return locked_(function () {
      const tab = sheet_();
      const last = tab.getLastRow();
      if (request.action === 'next') {
        if (last < 2) return {ok:true, row:null};
        const statuses = tab.getRange(2,8,last-1,2).getDisplayValues();
        const index = statuses.findIndex(function (status) { return status[0] === '대기' && !status[1]; });
        return {ok:true, row:index < 0 ? null : tab.getRange(index+2,1,1,9).getDisplayValues()[0]};
      }

      const transitions = {
        '대기':['저장 진행 중'],
        '저장 진행 중':['저장 완료','결과 확인 필요'],
        '저장 완료':['상신 진행 중'],
        '상신 진행 중':['상신 완료','결과 확인 필요']
      };
      if (!Array.isArray(request.entry) || request.entry.length !== 6 ||
          request.entry.some(function (value) { return typeof value !== 'string'; }) ||
          !/^[a-f0-9-]{36}$/i.test(request.entry[0]) ||
          typeof request.docNo !== 'string' || !/^\d{1,30}$/.test(request.docNo) ||
          !Object.prototype.hasOwnProperty.call(transitions, request.previous) ||
          !transitions[request.previous].includes(request.status))
        return {ok:false, code:'BAD_STATUS'};
      const matches = last < 2 ? [] : tab.getRange(2,1,last-1,1)
        .createTextFinder(request.entry[0]).matchEntireCell(true).findAll();
      if (matches.length !== 1) return {ok:false, code:'ROW_CHANGED'};
      const number = matches[0].getRow();
      const current = tab.getRange(number,1,1,9).getDisplayValues()[0];
      const expectedDoc = request.previous === '대기' ? '' : request.docNo;
      if (current[7] !== request.previous || current[8] !== expectedDoc ||
          JSON.stringify(current.slice(0,6)) !== JSON.stringify(request.entry))
        return {ok:false, code:'ROW_CHANGED'};
      tab.getRange(number,8,1,2).setNumberFormat('@').setValues([[request.status,request.docNo]]);
      return {ok:true};
    });
  } catch (error) {
    return {ok:false, code:'SCRIPT_ERROR'};
  }
}
