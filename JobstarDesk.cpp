#include <afxwin.h>
#include <afxdtctl.h>
#include <afxcmn.h>
#include <afxdlgs.h>
#include <atlimage.h>
#include <shlobj.h>
#include <shellapi.h>
#include <map>
#include <algorithm>
#include <WebView2.h>
#include <wrl.h>
#include <winrt/Windows.Foundation.Collections.h>
#include <winrt/Windows.Data.Json.h>
#include <array>
#include <filesystem>
#include <fstream>
#include <functional>
#include <memory>
#include <string>
#include <stdexcept>
#include <iterator>
#include <vector>
#include <regex>
#include "Defaults.h"
#include "Accounts.h"

using Microsoft::WRL::Callback;
using Microsoft::WRL::ComPtr;
using namespace winrt::Windows::Data::Json;

namespace {
constexpr wchar_t kList[] = L"/documentBox.aspx?id=FormBox";
constexpr wchar_t kNew[] = L"/Approval/Draft.aspx?mode=MQ%3d%3d&docid=MA%3d%3d&formId=NTg3";
constexpr wchar_t kDraftPrefix[] = L"/Approval/Draft.aspx?";
constexpr UINT kGo=100, kRefresh=110, kBack=120, kHome=130;
constexpr UINT kDate=140, kLoad=141, kSave=142, kSubmit=143;
using Reply=std::function<void(const JsonObject&)>;
struct CoString {
    LPWSTR value{};
    ~CoString() { CoTaskMemFree(value); }
    CString text() const { return value ? value : L""; }
};
CString from(const winrt::hstring& text) { return text.c_str(); }
void put(JsonObject& o,const wchar_t* field,const CString& value) {
    o.SetNamedValue(field,JsonValue::CreateStringValue(winrt::hstring(value.GetString())));
}
CString readUtf8(const std::filesystem::path& path) {
    std::ifstream stream(path,std::ios::binary);
    if (!stream) return {};
    const std::string bytes((std::istreambuf_iterator<char>(stream)),{});
    if (bytes.empty()) return {};
    const char* start=bytes.data();
    int count=static_cast<int>(bytes.size());
    if (count>=3 && bytes.compare(0,3,"\xef\xbb\xbf")==0) { start+=3; count-=3; }
    const int length=MultiByteToWideChar(CP_UTF8,MB_ERR_INVALID_CHARS,start,count,nullptr,0);
    if (!length) return {};
    CString text;
    MultiByteToWideChar(CP_UTF8,MB_ERR_INVALID_CHARS,start,count,text.GetBuffer(length),length);
    text.ReleaseBuffer(length);
    return text;
}
std::filesystem::path programDir() {
    wchar_t name[32768]{};
    GetModuleFileNameW(nullptr,name,32768);
    return std::filesystem::path(name).parent_path();
}
CString newToken() {
    GUID id{};
    if (FAILED(CoCreateGuid(&id))) winrt::throw_hresult(E_FAIL);
    wchar_t text[40]{};
    StringFromGUID2(id,text,40);
    return CString(text).Mid(1,36);
}
bool httpAddress(const CString& s) {
    return (s.Left(8).CompareNoCase(L"https://")==0 && s.GetLength()>8) ||
           (s.Left(7).CompareNoCase(L"http://")==0 && s.GetLength()>7);
}
bool trustedWeb(const CString& url) {
    static const CString prefix=L"https://script.google.com/macros/s/";
    if (url.Left(prefix.GetLength())!=prefix || url.Right(5)!=L"/exec") return false;
    auto id=url.Mid(prefix.GetLength(),url.GetLength()-prefix.GetLength()-5);
    return !id.IsEmpty() && id.SpanIncluding(L"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_")==id;
}
bool trustedFrame(const CString& url) {
    if (url.Left(8)!=L"https://") return false;
    const int slash=url.Find(L'/',8);
    const auto authority=url.Mid(8,slash<0?url.GetLength()-8:slash-8);
    return authority==L"script.googleusercontent.com" ||
           (authority.Right(static_cast<int>(wcslen(L"-script.googleusercontent.com")))==L"-script.googleusercontent.com" &&
            authority.SpanIncluding(L"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-.")==authority);
}
} // namespace

class DeskWindow final : public CFrameWnd {
    struct Pane {
        CStatic label;
        CEdit address;
        CButton go, back, refresh, home;
        ComPtr<ICoreWebView2Controller> controller;
        ComPtr<ICoreWebView2> view;
        CString initial;
    };
    std::array<Pane,3> panes_;
    ComPtr<ICoreWebView2Environment> environment_;
    ComPtr<ICoreWebView2Frame2> webFrame_;
    EventRegistrationToken frameMessage_{};
    CFont font_;
    CDateTimeCtrl calendar_;
    CButton load_, save_, submit_, settings_, mappingButton_;
    CStatic status_;
    CString jobstarOrigin_=JOBSTAR_ORIGIN;
    CString webUrl_=kWebDefault, key_, editor_, rpcNonce_, draftNonce_, draftDocument_;
    CString operation_, operationToken_, operationDate_, operationDoc_;
    Reply rpcReply_, draftReply_;
    bool ready_{}, closing_{}, bindingNew_{}, busy_{}, draftNavigating_{};
    ULONGLONG deadline_{}, nextPoll_{};

    void status(const CString& message) { if (status_.GetSafeHwnd()) status_.SetWindowText(message); }
    CString chosenDate() {
        SYSTEMTIME time{};
        if (calendar_.SendMessage(DTM_GETSYSTEMTIME,0,reinterpret_cast<LPARAM>(&time))!=GDT_VALID) return {};
        CString date;
        date.Format(L"%04u-%02u-%02u",time.wYear,time.wMonth,time.wDay);
        return date;
    }
    CString source(int pane) {
        CoString url;
        if (panes_[pane].view) panes_[pane].view->get_Source(&url.value);
        return url.text();
    }
    bool webSource() {
        CString current=source(2);
        const int query=current.FindOneOf(L"?#");
        if (query>=0) current=current.Left(query);
        return current==webUrl_;
    }
    bool draftSource() {
        const auto url=source(1);
        const CString prefix=jobstarOrigin_+kDraftPrefix;
        return url.Left(prefix.GetLength()).CompareNoCase(prefix)==0;
    }
    void finish(const CString& message) {
        busy_=false; bindingNew_=false;
        deadline_=0; nextPoll_=GetTickCount64()+15000;
        rpcReply_=nullptr; draftReply_=nullptr;
        rpcNonce_.Empty(); draftNonce_.Empty(); operation_.Empty();
        status(message);
        for (auto* button:{&load_,&save_,&submit_}) button->EnableWindow(TRUE);
    }
    void started() {
        busy_=true; deadline_=GetTickCount64()+45000;
        for (auto* button:{&load_,&save_,&submit_}) button->EnableWindow(FALSE);
    }
    void dropFrame() {
        if (webFrame_) webFrame_->remove_WebMessageReceived(frameMessage_);
        webFrame_.Reset();
    }
    void attachFrame(ICoreWebView2Frame* frame) {
        if (!webSource()) return;
        ComPtr<ICoreWebView2Frame2> api;
        if (FAILED(frame->QueryInterface(IID_PPV_ARGS(&api)))) return;
        dropFrame();
        webFrame_=api;
        const HRESULT hr=webFrame_->add_WebMessageReceived(
            Callback<ICoreWebView2FrameWebMessageReceivedEventHandler>(
                [this](ICoreWebView2Frame*,ICoreWebView2WebMessageReceivedEventArgs* args) -> HRESULT {
                    if (closing_ || !webSource()) return S_OK;
                    CoString url;
                    args->get_Source(&url.value);
                    if (trustedFrame(url.text())) onMessage(args,true);
                    return S_OK;
                }).Get(),&frameMessage_);
        if (FAILED(hr)) webFrame_.Reset();
    }
    void onMessage(ICoreWebView2WebMessageReceivedEventArgs* args,bool fromWeb) {
        auto& handler=fromWeb?rpcReply_:draftReply_;
        const auto& nonce=fromWeb?rpcNonce_:draftNonce_;
        if (!handler || nonce.IsEmpty()) return;
        CoString raw;
        if (FAILED(args->TryGetWebMessageAsString(&raw.value)) || !raw.value) return;
        try {
            JsonObject response=JsonObject::Parse(raw.value);
            if (from(response.GetNamedString(L"nonce",L""))!=nonce) return;
            auto callback=std::move(handler);
            handler=nullptr;
            callback(response);
        } catch (...) { finish(L"화면 응답을 처리하지 못했습니다."); }
    }
    JsonObject request(const wchar_t* action,const CString& date) {
        JsonObject out;
        put(out,L"action",action); put(out,L"date",date); put(out,L"token",newToken());
        return out;
    }
    void rpc(JsonObject data,Reply callback) {
        if (!webFrame_ || !webSource() || key_.IsEmpty()) {
            finish(L"오른쪽에서 등록된 업무일지 웹앱과 연결 키를 확인하세요.");
            return;
        }
        rpcNonce_=newToken();
        // The key is sent only after the frame confirms that the Apps Script bridge is present.
        const CString frameGuard=L"location.protocol==='https:' && (location.hostname==='script.googleusercontent.com'||location.hostname.endsWith('-script.googleusercontent.com'))";
        CString js=L"(async()=>{if(!("+frameGuard+L"))return;const n='"+rpcNonce_+
            L"';const post=x=>window.chrome.webview.postMessage(JSON.stringify({nonce:n,...x}));"
            L"const run=window.google?.script?.run;if(!document.querySelector('#form #work')||typeof run?.jobstarPcRequest!=='function'){post({ok:false,code:'BRIDGE'});return;}"
            L"run.withSuccessHandler(x=>post({...x,nonce:n})).withFailureHandler(()=>post({ok:false,code:'RPC'})).jobstarPcRequest(";
        put(data,L"key",key_);
        js+=from(data.Stringify())+L");})();";
        rpcReply_=std::move(callback);
        deadline_=GetTickCount64()+45000;
        if (FAILED(webFrame_->ExecuteScript(js,nullptr))) finish(L"Google 웹앱 탭에 연결하지 못했습니다.");
    }
    bool ok(const JsonObject& data) {
        if (data.GetNamedBoolean(L"ok",false)) return true;
        const auto error=from(data.GetNamedString(L"code",L""));
        if (error==L"BRIDGE") finish(L"Apps Script를 새 버전으로 배포한 뒤 웹앱을 새로고침하세요.");
        else if (error==L"UNAUTHORIZED" || error==L"KEY_NOT_CONFIGURED") finish(L"PC와 Apps Script의 연결 키를 확인하세요.");
        else if (error==L"SAVE_FIRST") finish(L"이 날짜의 최신 기안을 먼저 저장하세요.");
        else if (error==L"ROW_CHANGED") finish(L"시트 내용 또는 처리 상태가 바뀌었습니다. 날짜를 다시 불러오세요.");
        else finish(L"업무일지 연결 오류 "+error);
        return false;
    }
    void draftScript(const CString& code,Reply callback,bool editor=false) {
        if (!draftSource() || draftNavigating_ || (editor && editor_.IsEmpty())) { finish(L"가운데 기안 수정 화면과 편집기 파일을 확인하세요."); return; }
        draftNonce_=newToken();
        CString js=L"(async()=>{const n='"+draftNonce_+L"';const post=x=>window.chrome.webview.postMessage(JSON.stringify({nonce:n,...x}));try{\n";
        if (editor) js+=editor_+L"\n";
        js+=code+L"\n}catch(e){post({ok:false,error:String(e?.message||e)});}})();";
        draftReply_=std::move(callback);
        deadline_=GetTickCount64()+45000;
        if (FAILED(panes_[1].view->ExecuteScript(js,nullptr))) finish(L"기안 화면을 읽지 못했습니다.");
    }
    std::filesystem::path mappingPath() const { return localDir_/L"기안_입력위치.ini"; }

    static CString sectionFor(const CString& key) {
        ULONGLONG hash=14695981039346656037ULL;
        for (int i=0;i<key.GetLength();i++) { hash^=static_cast<unsigned short>(key[i]); hash*=1099511628211ULL; }
        CString section; section.Format(L"Form-%016llX",static_cast<unsigned long long>(hash));
        return section;
    }

    CString iniValue(const CString& section,const wchar_t* key) const {
        const auto path=mappingPath();
        CString value;
        const auto count=GetPrivateProfileStringW(section,key,L"",value.GetBuffer(32768),32768,path.c_str());
        value.ReleaseBuffer(static_cast<int>(count));
        return value;
    }

    JsonObject mappings() const {
        JsonObject out;
        const auto path=mappingPath();
        std::vector<wchar_t> sections(32768);
        GetPrivateProfileSectionNamesW(sections.data(),static_cast<DWORD>(sections.size()),path.c_str());
        for (auto name=sections.data();*name;name+=wcslen(name)+1) {
            try {
                const auto text=iniValue(name,L"Mapping");
                if (text.IsEmpty()) continue;
                const auto stored=JsonObject::Parse(text.GetString());
                const auto key=stored.GetNamedString(L"key");
                if (sectionFor(from(key))==name) out.SetNamedValue(key,stored);
            } catch (...) {}
        }
        return out;
    }

    CString mappingJS() const {
        return L"const saved="+from(mappings().Stringify())+
               L";const currentName=document.querySelector('#lbl양식이름')?.textContent?.trim();"
               L"let mapping=null;try{const mapper=templateMapper();mapping=Object.prototype.hasOwnProperty.call(saved,mapper.key)?saved[mapper.key]:null;}"
               L"catch(e){if(currentName!=='시설안전점검 및 업무일지')throw e;}"
               L"if(!mapping&&currentName!=='시설안전점검 및 업무일지')throw Error('이 양식은 입력 위치를 먼저 지정하세요.');\n";
    }

    void chooseMapping() {
        if (busy_ || !draftSource()) { status(L"가운데에서 편집 가능한 기안문서를 먼저 열어 주세요."); return; }
        started();
        status(L"① 날짜 문단 → ② 보수내용 칸 → ③ 업무내용 칸 순서로 클릭하세요. Esc로 취소합니다.");
        const CString js=L"const m=templateMapper();m.clearMarks();const positions=[];try{"
            L"for(const field of ['date','repair','work']){const position=await m.pick(field);"
            L"positions.push(position);m.mark(position,positions.length);}"
            L"m.resolve({key:m.key,positions});post({ok:true,mapping:{key:m.key,name:m.name,positions}});"
            L"}catch(e){m.clearMarks();throw e;}";
        draftScript(js,[this](const JsonObject& result) {
            if (!result.GetNamedBoolean(L"ok",false)) {
                finish(from(result.GetNamedString(L"error",L"입력 위치를 저장하지 못했습니다."))); return;
            }
            const auto mapping=result.GetNamedObject(L"mapping");
            const auto key=from(mapping.GetNamedString(L"key"));
            const auto section=sectionFor(key);
            const auto path=mappingPath();
            if (!std::filesystem::exists(path)) {
                std::ofstream file(path,std::ios::binary);
                const unsigned char bom[]={0xff,0xfe};
                file.write(reinterpret_cast<const char*>(bom),2);
                if (!file) { finish(L"입력 위치 INI를 만들지 못했습니다."); return; }
            }
            const auto text=from(mapping.Stringify());
            if (text.GetLength()>15000 || !WritePrivateProfileStringW(section,L"Mapping",text,path.c_str())) {
                finish(L"입력 위치를 INI에 저장하지 못했습니다."); return;
            }
            finish(L"양식 입력 위치를 저장했습니다. 위치 지정 버튼으로 다시 수정할 수 있습니다.");
        },true);
        if (busy_) deadline_=GetTickCount64()+65000;
    }

    static CString column(const JsonArray& row,unsigned i) { return from(row.GetStringAt(i)); }
    static CString documentJS() {
        return L"const label=()=>document.querySelector('#LabelDocDescript')?.textContent?.match(/문서\\s*No\\s*[:：]\\s*(\\d+)/i)?.[1]||'';"
               L"const form=()=>Boolean(document.querySelector('#lbl양식이름')?.textContent?.trim());\n";
    }
    static JsonObject entry(const JsonArray& row) {
        JsonObject out;
        put(out,L"title",column(row,1)); put(out,L"dateLabel",column(row,2));
        put(out,L"repair",column(row,3)); put(out,L"work",column(row,4));
        return out;
    }
    void apply(const JsonArray& row,const CString& number) {
        JsonObject values=entry(row);
        put(values,L"docNo",number);
        CString js=documentJS()+mappingJS()+L"const a="+from(values.Stringify())+
            L";if(!form()||label()!==a.docNo)throw Error('문서번호와 양식명을 확인하세요.');"
            L"await editDocument({...a,mapping,apply:true});"
            L"for(let n=0;n<20;n++){const result=await editDocument({...a,mapping,apply:false});if(Object.values(result).every(Boolean)){post({ok:true});return;}await new Promise(r=>setTimeout(r,250));}throw Error('제목 또는 본문 입력을 확인하지 못했습니다.');";
        draftScript(js,[this,row,number](const JsonObject& result) {
            if (!result.GetNamedBoolean(L"ok",false)) { finish(from(result.GetNamedString(L"error",L"입력 오류"))); return; }
            auto data=request(L"dailyAck",column(row,0));
            put(data,L"revision",column(row,5)); put(data,L"docNo",number);
            rpc(data,[this,number](const JsonObject& ack) {
                if (ok(ack)) { draftDocument_=number; finish(L"기안 입력 완료 · 문서번호 "+number); }
            });
        },true);
    }
    void newDraft(const JsonArray& row) {
        auto data=request(L"dailyClaim",column(row,0));
        const auto token=from(data.GetNamedString(L"token"));
        put(data,L"revision",column(row,5));
        rpc(data,[this,row,token](const JsonObject& claim) {
            if (!ok(claim)) return;
            bindingNew_=true;
            pendingRow_=row; pendingToken_=token;
            deadline_=GetTickCount64()+45000;
            status(L"새 업무일자 기안 화면을 여는 중입니다.");
            if (FAILED(panes_[1].view->Navigate(jobstarOrigin_+kNew))) finish(L"새 기안 연결 대기 상태를 확인하세요.");
        });
    }
    void useOpenDraft(const JsonArray& row) {
        draftScript(documentJS()+mappingJS()+
            L"const p=new URLSearchParams(location.search);if(p.get('docid')!=='MA=='||!p.get('formId')||!form()||!label())"
            L"throw Error('연결하려는 양식의 새 기안 화면을 열어 주세요.');post({ok:true,number:label()});",
            [this,row](const JsonObject& info) {
                if (!info.GetNamedBoolean(L"ok",false)) { finish(from(info.GetNamedString(L"error",L"새 기안 화면을 확인하세요."))); return; }
                const auto number=from(info.GetNamedString(L"number"));
                auto claim=request(L"dailyClaim",column(row,0));
                const auto token=from(claim.GetNamedString(L"token"));
                put(claim,L"revision",column(row,5));
                rpc(claim,[this,row,number,token](const JsonObject& claimed) {
                    if (!ok(claimed)) return;
                    auto bind=request(L"dailyBind",column(row,0));
                    put(bind,L"token",token); put(bind,L"docNo",number);
                    rpc(bind,[this,row,number](const JsonObject& bound) { if (ok(bound)) apply(row,number); });
                });
            },true);
    }
    JsonArray pendingRow_;
    CString pendingToken_;
    void bindNew() {
        bindingNew_=false;
        draftScript(documentJS()+
            L"for(let n=0;n<40;n++){if(form()&&label()&&window.se?.getPublishingHtml){post({ok:true,number:label()});return;}await new Promise(r=>setTimeout(r,250));}throw Error('새 기안의 양식과 문서번호가 준비되지 않았습니다.');",
            [this](const JsonObject& result) {
                if (!result.GetNamedBoolean(L"ok",false)) { finish(from(result.GetNamedString(L"error",L"기안 연결 대기를 확인하세요."))); return; }
                const auto number=from(result.GetNamedString(L"number"));
                auto row=pendingRow_;
                auto bind=request(L"dailyBind",column(row,0));
                put(bind,L"token",pendingToken_); put(bind,L"docNo",number);
                rpc(bind,[this,row,number](const JsonObject& bound) { if (ok(bound)) apply(row,number); });
            });
    }
    void handleDay(const JsonObject& reply,const CString& command,bool automatic) {
        if (!ok(reply)) return;
        const auto value=reply.GetNamedValue(L"daily",JsonValue::CreateNullValue());
        if (value.ValueType()==JsonValueType::Null) { finish(L"선택 날짜의 업무일지가 없습니다."); return; }
        const auto row=value.GetArray();
        if (row.Size()<11) { finish(L"일자별 업무일지 응답 형식이 다릅니다."); return; }
        const auto number=column(row,6);
        const auto state=column(row,10);
        if (state==L"상신 완료" || state==L"결과 확인 필요" || state.Find(L"진행 중")>=0) {
            finish(L"잡스타 상태 · "+state); return;
        }
        if (command==L"load") {
            if (automatic && !number.IsEmpty() && draftDocument_==number && column(row,5)==column(row,7)) { finish(L"선택 날짜 최신 입력 확인 완료."); return; }
            if (number.IsEmpty()) {
                if (!column(row,8).IsEmpty()) { finish(L"시트에 기안 연결 대기가 있습니다. 기존 문서를 먼저 확인하세요."); return; }
                if (!panes_[1].view) { finish(L"가운데 브라우저를 준비 중입니다."); return; }
                if (automatic && draftSource() && draftDocument_.IsEmpty()) {
                    finish(L"가운데 기안의 내용을 확인한 뒤 날짜 불러오기를 눌러 주세요."); return;
                }
                const auto current=source(1);
                if (!automatic && draftSource() &&
                    (current.Find(L"docid=MA%3d%3d")>=0 || current.Find(L"docid=MA%3D%3D")>=0 || current.Find(L"docid=MA==")>=0))
                    useOpenDraft(row);
                else newDraft(row);
            } else {
                if (!draftSource()) { finish(L"가운데에서 문서번호 "+number+L"의 수정 화면을 열어 주세요."); return; }
                apply(row,number);
            }
        } else {
            if (number.IsEmpty() || column(row,5)!=column(row,7)) { finish(L"이 날짜의 최신 내용을 먼저 기안에 반영하세요."); return; }
            verifyAndDispatch(row,command);
        }
    }
    void verifyAndDispatch(const JsonArray& row,const CString& command) {
        const auto number=column(row,6);
        const auto values=from(entry(row).Stringify());
        CString js=documentJS()+mappingJS()+L"if(!form()||label()!=="+quoted(number)+L") throw Error('선택 날짜와 기안 문서번호가 다릅니다.');"
            L"const result=await editDocument({..."+values+L",mapping,apply:false});post({ok:Object.values(result).every(Boolean)});";
        draftScript(js,[this,row,command,number](const JsonObject& reply) {
            if (!reply.GetNamedBoolean(L"ok",false)) { finish(from(reply.GetNamedString(L"error",L"화면의 기안과 시트 내용이 다릅니다."))); return; }
            auto begin=request(L"dailyBegin",column(row,0));
            const auto token=from(begin.GetNamedString(L"token"));
            put(begin,L"docNo",number); put(begin,L"revision",column(row,5)); put(begin,L"operation",command);
            rpc(begin,[this,row,command,number,token](const JsonObject& result) {
                if (!ok(result)) return;
                operation_=command; operationToken_=token; operationDate_=column(row,0); operationDoc_=number;
                const CString button=command==L"submit" ? L"#btnDraft" : L"#btnTmpSave";
                CString js=documentJS()+L"const b=document.querySelector("+quoted(button)+L");"
                    L"if(!b||b.disabled||!form()||label()!=="+quoted(number)+L"){post({ok:false});return;}b.click();";
                draftScript(js,[this](const JsonObject&) { completeOperation(false); });
            });
        },true);
    }
    static CString quoted(const CString& text) {
        return from(JsonValue::CreateStringValue(winrt::hstring(text.GetString())).Stringify());
    }
    void completeOperation(bool success) {
        if (operation_.IsEmpty()) return;
        const auto command=operation_;
        operation_.Empty(); draftReply_=nullptr;
        auto data=request(L"dailyEnd",operationDate_);
        put(data,L"token",operationToken_); put(data,L"docNo",operationDoc_);
        data.SetNamedValue(L"success",JsonValue::CreateBooleanValue(success));
        rpc(data,[this,success,command](const JsonObject& result) {
            if (!ok(result)) return;
            if (!success) finish(L"잡스타 결과를 확인해 주세요. 자동 재시도하지 않습니다.");
            else finish(command==L"submit"?L"상신 완료":L"저장 완료");
        });
    }
    void startDay(const CString& command,bool automatic=false) {
        if (busy_ || !ready_ || draftNavigating_ || !webSource()) return;
        const auto date=chosenDate();
        if (date.IsEmpty()) return;
        if (command==L"submit" && AfxMessageBox(date+L" 업무일지를 상신할까요?",MB_YESNO|MB_ICONQUESTION)!=IDYES) return;
        started();
        status(L"선택 날짜의 업무일지를 확인하고 있습니다.");
        rpc(request(L"dailyGet",date),[this,command,automatic](const JsonObject& data){handleDay(data,command,automatic);});
    }
    void installBrowserHandlers(int i) {
        auto& view=panes_[i].view;
        EventRegistrationToken ignored{};
        view->add_SourceChanged(Callback<ICoreWebView2SourceChangedEventHandler>(
            [this,i](ICoreWebView2*,ICoreWebView2SourceChangedEventArgs*) -> HRESULT {
                if (!closing_) panes_[i].address.SetWindowText(source(i));
                return S_OK;
            }).Get(),&ignored);
        view->add_NavigationStarting(Callback<ICoreWebView2NavigationStartingEventHandler>(
            [this,i](ICoreWebView2*,ICoreWebView2NavigationStartingEventArgs* args) -> HRESULT {
                CoString uri;
                args->get_Uri(&uri.value);
                if (!httpAddress(uri.text()) && uri.text()!=L"about:blank") { args->put_Cancel(TRUE); return S_OK; }
                if (i==2) dropFrame();
                if (i==1) { draftNavigating_=true; draftDocument_.Empty(); }
                return S_OK;
            }).Get(),&ignored);
        view->add_NavigationCompleted(Callback<ICoreWebView2NavigationCompletedEventHandler>(
            [this,i](ICoreWebView2*,ICoreWebView2NavigationCompletedEventArgs* args) -> HRESULT {
                if (closing_) return S_OK;
                if (i==1) {
                    draftNavigating_=false;
                    if (bindingNew_) {
                        BOOL success=FALSE;
                        args->get_IsSuccess(&success);
                        if (success && draftSource()) bindNew();
                        else finish(L"새 기안을 연결하지 못했습니다. 로그인 상태와 연결 대기 행을 확인해 주세요.");
                    }
                }
                return S_OK;
            }).Get(),&ignored);
        if (i==2) {
            ComPtr<ICoreWebView2_4> v4;
            if (SUCCEEDED(view.As(&v4))) v4->add_FrameCreated(
                Callback<ICoreWebView2FrameCreatedEventHandler>(
                    [this](ICoreWebView2*,ICoreWebView2FrameCreatedEventArgs* args) -> HRESULT {
                        ComPtr<ICoreWebView2Frame> frame;
                        if (!closing_ && SUCCEEDED(args->get_Frame(&frame))) attachFrame(frame.Get());
                        return S_OK;
                    }).Get(),&ignored);
        }
        if (i==1) {
            view->add_WebMessageReceived(Callback<ICoreWebView2WebMessageReceivedEventHandler>(
                [this](ICoreWebView2*,ICoreWebView2WebMessageReceivedEventArgs* args) -> HRESULT {
                    CoString url;
                    args->get_Source(&url.value);
                    if (!closing_ && draftSource() && url.text()==source(1)) onMessage(args,false);
                    return S_OK;
                }).Get(),&ignored);
            view->add_ScriptDialogOpening(Callback<ICoreWebView2ScriptDialogOpeningEventHandler>(
                [this](ICoreWebView2*,ICoreWebView2ScriptDialogOpeningEventArgs* args) -> HRESULT {
                    CoString content;
                    args->get_Message(&content.value);
                    const auto text=content.text();
                    const auto command=operation_;
                    if (command==L"submit" && text==L"상신 하시겠습니까?") {
                        args->Accept();
                        return S_OK;
                    }
                    if ((command==L"save" && text==L"저장되었습니다") ||
                        (command==L"submit" && text==L"상신되었습니다")) {
                        args->Accept(); completeOperation(true); return S_OK;
                    }
                    const bool accepted=AfxMessageBox(text,MB_OKCANCEL|MB_ICONINFORMATION)==IDOK;
                    if (accepted) args->Accept();
                    if (!command.IsEmpty()) completeOperation(false);
                    return S_OK;
                }).Get(),&ignored);
        }
    }
    void initViews() {
        const auto profile=DeskProfileName();
        if (profile.IsEmpty()) { status(L"저장한 계정 조합을 읽지 못했습니다."); return; }
        const auto data=(localDir_/L"웹 프로필"/profile.GetString()).wstring();
        HRESULT hr=CreateCoreWebView2EnvironmentWithOptions(nullptr,data.c_str(),nullptr,
            Callback<ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler>(
                [this](HRESULT result,ICoreWebView2Environment* value) -> HRESULT {
                    if (closing_) return S_OK;
                    if (FAILED(result) || !value) { status(L"Microsoft Edge WebView2 Runtime 설치 상태를 확인하세요."); return S_OK; }
                    environment_=value;
                    for (int i=0;i<3;i++) {
                        const auto creation=environment_->CreateCoreWebView2Controller(m_hWnd,
                            Callback<ICoreWebView2CreateCoreWebView2ControllerCompletedHandler>(
                                [this,i](HRESULT result,ICoreWebView2Controller* controller) -> HRESULT {
                                    if (closing_) return S_OK;
                                    if (FAILED(result) || !controller) { status(L"브라우저 영역을 만들지 못했습니다."); return S_OK; }
                                    panes_[i].controller=controller;
                                    if (FAILED(controller->get_CoreWebView2(&panes_[i].view))) return S_OK;
                                    if (i==1) {
                                        ComPtr<ICoreWebView2Settings> settings;
                                        if (SUCCEEDED(panes_[i].view->get_Settings(&settings)))
                                            settings->put_AreDefaultScriptDialogsEnabled(FALSE);
                                    }
                                    installBrowserHandlers(i);
                                    panes_[i].view->Navigate(panes_[i].initial);
                                    ready_=panes_[0].view && panes_[1].view && panes_[2].view;
                                    layout();
                                    return S_OK;
                                }).Get());
                        if (FAILED(creation)) status(L"브라우저를 초기화할 수 없습니다.");
                    }
                    return S_OK;
                }).Get());
        if (FAILED(hr)) status(L"WebView2를 시작하지 못했습니다.");
    }
    std::filesystem::path localDir_;
    CEdit photoTitle_;
    CButton addPhotoTitle_, attachPhoto_, viewPhoto_, folderIcon_, folderChoose_;
    HICON folderImage_{};
    CTreeCtrl photos_;
    std::map<HTREEITEM,std::filesystem::path> photoPaths_;
    void loadPhotos();
    void addPhotoTitle();
    void attachPhoto();
    void showPhoto();
    void chooseFolder();
    void openFolder();

    void layout() {
        if (!calendar_.GetSafeHwnd()) return;
        CRect bounds; GetClientRect(&bounds);
        const int width=bounds.Width(), height=bounds.Height();
        if (width<300 || height<300) return;
        const int split1=width*27/100, split2=width*71/100;
        const int xs[]={0,split1,split2,width};
        auto move=[](CWnd& control,int x,int y,int w,int h) { control.MoveWindow(x,y,(std::max)(1,w),h); };
        for (int i=0;i<3;i++) {
            auto& p=panes_[i];
            const int left=xs[i]+6, right=xs[i+1]-6, area=right-left;
            move(p.label,left,6,area-(i==2?62:0),22);
            if (i==1) { move(p.label,left,6,area-87,22); move(mappingButton_,right-84,4,84,23); }
            if (i==2) move(settings_,right-59,4,59,23);
            move(p.back,left,29,27,27); move(p.refresh,left+29,29,35,27);
            move(p.home,left+66,29,42,27); move(p.address,left+110,29,area-151,27);
            move(p.go,right-39,29,39,27);
            if (p.controller) {
                RECT surface={left,i==2?337:62,right,(std::max)(338,height-30)};
                p.controller->put_Bounds(surface);
                p.controller->put_IsVisible(TRUE);
            }
        }
        const int left=split2+6, widthRight=width-left-6;
        move(calendar_,left,65,widthRight,27);
        const int third=widthRight/3;
        move(load_,left,97,third-3,29);
        move(save_,left+third,97,third-3,29);
        move(submit_,left+third*2,97,third,29);
        move(photoTitle_,left,135,widthRight-42,25);
        move(addPhotoTitle_,left+widthRight-38,135,38,25);
        move(photos_,left,166,widthRight,88);
        move(attachPhoto_,left,260,widthRight/2-3,27);
        move(viewPhoto_,left+widthRight/2,260,widthRight/2,27);
        move(folderIcon_,left,294,44,32);
        move(folderChoose_,left+49,294,widthRight-49,32);
        move(status_,8,height-25,width-16,22);
    }
    void go(int i) {
        if (i==1 && busy_) { status(L"현재 기안 처리가 끝난 뒤 이동하세요."); return; }
        CString url; panes_[i].address.GetWindowText(url); url.Trim();
        if (!httpAddress(url)) { status(L"http:// 또는 https://로 시작하는 주소를 입력하세요."); return; }
        if (panes_[i].view) panes_[i].view->Navigate(url);
    }
public:
    BOOL PreTranslateMessage(MSG* msg) override {
        if (msg->message==WM_KEYDOWN && msg->wParam==VK_RETURN) {
            for (int i=0;i<3;i++) if (msg->hwnd==panes_[i].address.GetSafeHwnd()) { go(i); return TRUE; }
        }
        return CFrameWnd::PreTranslateMessage(msg);
    }
    void PostNcDestroy() override {}
    BOOL OnCommand(WPARAM w,LPARAM l) override {
        const auto id=LOWORD(w);
        if (id>=kGo && id<kGo+3) { go(id-kGo); return TRUE; }
        if (id==kLoad || id==kSave || id==kSubmit) {
            if (!busy_) {
                if (!ready_ || !webSource() || !webFrame_) status(L"오른쪽 업무일지 웹앱을 열고 화면이 표시될 때까지 기다려 주세요.");
                else startDay(id==kLoad?L"load":id==kSave?L"save":L"submit");
            }
            return TRUE;
        }
        if (id==158) { chooseMapping(); return TRUE; }
        if (id==157) {
            if (busy_) status(L"현재 기안 처리가 끝난 뒤 계정 설정을 열어 주세요.");
            else {
                const auto before=DeskProfileName();
                if (EditDeskAccounts(this)) status(before==DeskProfileName()
                    ? L"계정 설정을 저장했습니다."
                    : L"계정 조합을 저장했습니다. 프로그램을 다시 열면 해당 프로필로 연결됩니다.");
            }
            return TRUE;
        }
        if (id==150) { addPhotoTitle(); return TRUE; }
        if (id==151) { attachPhoto(); return TRUE; }
        if (id==152) { showPhoto(); return TRUE; }
        if (id==155) { openFolder(); return TRUE; }
        if (id==156) { chooseFolder(); return TRUE; }
        for (int i=0;i<3;i++) {
            auto& p=panes_[i];
            if (id!=kRefresh+i && id!=kBack+i && id!=kHome+i) continue;
            if (!p.view || (i==1 && busy_)) return TRUE;
            if (id==kRefresh+i) p.view->Reload();
            else if (id==kBack+i) p.view->GoBack();
            else p.view->Navigate(p.initial);
            return TRUE;
        }
        return CFrameWnd::OnCommand(w,l);
    }
    BOOL OnNotify(WPARAM w,LPARAM l,LRESULT* result) override {
        const auto* notification=reinterpret_cast<NMHDR*>(l);
        if (notification && notification->idFrom==kDate && notification->code==DTN_DATETIMECHANGE) nextPoll_=0;
        if (notification && notification->idFrom==153 && notification->code==NM_DBLCLK) {
            showPhoto(); *result=0; return TRUE;
        }
        return CFrameWnd::OnNotify(w,l,result);
    }
    afx_msg int OnCreate(LPCREATESTRUCT cs) {
        if (CFrameWnd::OnCreate(cs)==-1) return -1;
        const auto directory=programDir();
        WCHAR local[32768]{};
        if (!GetEnvironmentVariableW(L"LOCALAPPDATA",local,32768)) wcscpy_s(local,L".");
        localDir_=std::filesystem::path(local)/L"JobstarDesk";
        std::error_code ec;
        std::filesystem::create_directories(localDir_,ec);
        editor_=readUtf8(directory/L"scripts"/L"editor.js");
        try {
            const auto contents=readUtf8(directory/L"jobstar-pc.json");
            if (!contents.IsEmpty()) {
                const auto config=JsonObject::Parse(contents.GetString());
                auto origin=from(config.GetNamedString(L"jobstarOrigin",L""));
                origin.Trim();
                if (origin.Right(1)==L"/") origin.Truncate(origin.GetLength()-1);
                static const std::wregex originPattern(L"https?://[A-Za-z0-9][A-Za-z0-9.-]*(:[0-9]{1,5})?",
                    std::regex_constants::icase);
                if (std::regex_match(origin.GetString(),originPattern)) jobstarOrigin_=origin;
                const auto url=from(config.GetNamedString(L"url",L""));
                const auto key=from(config.GetNamedString(L"key",L""));
                if (trustedWeb(url) && key.GetLength()==64 && key.SpanIncluding(L"0123456789abcdef")==key) {
                    webUrl_=url; key_=key;
                }
            }
        } catch (...) {}
        font_.CreatePointFont(90,L"맑은 고딕");
        const DWORD child=WS_CHILD|WS_VISIBLE;
        const auto rect=CRect(0,0,1,1);
        const wchar_t* names[]={L"잡스타 문서 목록",L"업무일지 기안",L"모바일 업무일지 웹앱"};
        const CString urls[]={jobstarOrigin_+kList,L"about:blank",webUrl_};
        for (int i=0;i<3;i++) {
            auto& p=panes_[i]; p.initial=urls[i];
            p.label.Create(names[i],child,rect,this);
            p.address.Create(child|WS_BORDER|WS_TABSTOP|ES_AUTOHSCROLL,rect,this,200+i);
            p.address.SetWindowText(urls[i]);
            p.back.Create(L"‹",child|WS_TABSTOP,rect,this,kBack+i);
            p.refresh.Create(L"갱신",child|WS_TABSTOP,rect,this,kRefresh+i);
            p.home.Create(L"기본",child|WS_TABSTOP,rect,this,kHome+i);
            p.go.Create(L"이동",child|WS_TABSTOP,rect,this,kGo+i);
            for (CWnd* item:std::array<CWnd*,6>{&p.label,&p.address,&p.back,&p.refresh,&p.home,&p.go}) item->SetFont(&font_);
        }
        mappingButton_.Create(L"입력 위치 지정",child|WS_TABSTOP,rect,this,158);
        mappingButton_.SetFont(&font_);
        settings_.Create(L"설정",child|WS_TABSTOP,rect,this,157);
        settings_.SetFont(&font_);
        calendar_.Create(child|WS_TABSTOP|DTS_SHORTDATEFORMAT,rect,this,kDate);
        calendar_.SetFormat(L"yyyy-MM-dd");
        load_.Create(L"불러오기",child|WS_TABSTOP,rect,this,kLoad);
        save_.Create(L"저장",child|WS_TABSTOP,rect,this,kSave);
        submit_.Create(L"상신",child|WS_TABSTOP,rect,this,kSubmit);
        photoTitle_.Create(child|WS_BORDER|WS_TABSTOP|ES_AUTOHSCROLL,rect,this,154);
        photoTitle_.LimitText(100);
        photoTitle_.SetCueBanner(L"참고 사진 제목");
        addPhotoTitle_.Create(L"+",child|WS_TABSTOP,rect,this,150);
        attachPhoto_.Create(L"JPG 넣기",child|WS_TABSTOP,rect,this,151);
        viewPhoto_.Create(L"크게 보기",child|WS_TABSTOP,rect,this,152);
        folderIcon_.Create(L"폴더 열기",child|WS_TABSTOP,rect,this,155);
        folderChoose_.Create(L"바로가기 폴더 지정",child|WS_TABSTOP,rect,this,156);
        SHSTOCKICONINFO stock{sizeof(SHSTOCKICONINFO)};
        if (SUCCEEDED(SHGetStockIconInfo(SIID_FOLDEROPEN,SHGSI_ICON|SHGSI_SMALLICON,&stock))) {
            folderImage_=stock.hIcon;
            folderIcon_.ModifyStyle(0,BS_ICON);
            folderIcon_.SetIcon(folderImage_);
        }
        folderChoose_.SetFont(&font_);
        photos_.Create(child|WS_BORDER|TVS_HASLINES|TVS_LINESATROOT|TVS_HASBUTTONS|TVS_SHOWSELALWAYS,rect,this,153);
        status_.Create(L"브라우저를 준비하고 있습니다.",child|SS_LEFTNOWORDWRAP,rect,this);
        for (CWnd* item:std::array<CWnd*,10>{&calendar_,&load_,&save_,&submit_,&photoTitle_,&addPhotoTitle_,&attachPhoto_,&viewPhoto_,&photos_,&status_})
            item->SetFont(&font_);
        loadPhotos();
        initViews();
        SetTimer(1,1000,nullptr);
        return 0;
    }
    afx_msg void OnSize(UINT kind,int w,int h) { CFrameWnd::OnSize(kind,w,h); layout(); }
    afx_msg void OnGetMinMaxInfo(MINMAXINFO* info) {
        CFrameWnd::OnGetMinMaxInfo(info);
        info->ptMinTrackSize.x=1060; info->ptMinTrackSize.y=650;
    }
    afx_msg void OnTimer(UINT_PTR id) {
        if (id!=1 || closing_) return;
        const auto now=GetTickCount64();
        if (busy_ && now>=deadline_) {
            if (!operation_.IsEmpty()) completeOperation(false);
            else finish(L"연결 시간이 지났습니다. 화면과 시트 상태를 확인하세요.");
        }
        if (!busy_ && ready_ && webFrame_ && !key_.IsEmpty() && now>=nextPoll_) startDay(L"load",true);
    }
    afx_msg void OnDestroy() {
        closing_=true; KillTimer(1); dropFrame();
        if (folderImage_) { folderIcon_.SetIcon(nullptr); DestroyIcon(folderImage_); folderImage_=nullptr; }
        for (auto& p:panes_) if (p.controller) p.controller->Close();
        CFrameWnd::OnDestroy();
    }
    DECLARE_MESSAGE_MAP()
};
BEGIN_MESSAGE_MAP(DeskWindow,CFrameWnd)
    ON_WM_CREATE()
    ON_WM_SIZE()
    ON_WM_GETMINMAXINFO()
    ON_WM_TIMER()
    ON_WM_DESTROY()
END_MESSAGE_MAP()

namespace {
void writeUtf8(const std::filesystem::path& path,const CString& text) {
    const int bytes=WideCharToMultiByte(CP_UTF8,0,text,text.GetLength(),nullptr,0,nullptr,nullptr);
    if (bytes<=0) throw std::runtime_error("Invalid text");
    std::string buffer(bytes,'\0');
    if (!WideCharToMultiByte(CP_UTF8,0,text,text.GetLength(),buffer.data(),bytes,nullptr,nullptr))
        throw std::runtime_error("Invalid text");
    std::ofstream out(path,std::ios::binary|std::ios::trunc);
    out.write(buffer.data(),bytes);
    out.close();
    if (!out) throw std::runtime_error("Write failed");
}
class PictureWindow final : public CFrameWnd {
    ATL::CImage image_;
public:
    bool open(const std::filesystem::path& image,const CString& title,CWnd* owner) {
        if (FAILED(image_.Load(image.c_str()))) return false;
        if (!Create(nullptr,title,WS_OVERLAPPEDWINDOW,CRect(0,0,880,730),owner)) return false;
        CenterWindow(owner); ShowWindow(SW_SHOW); return true;
    }
    afx_msg void OnPaint() {
        CPaintDC dc(this);
        CRect frame; GetClientRect(&frame);
        dc.FillSolidRect(frame,RGB(28,35,39));
        const int iw=image_.GetWidth(), ih=image_.GetHeight();
        if (iw<=0 || ih<=0) return;
        const auto scale=(std::min)(double(frame.Width())/iw,double(frame.Height())/ih);
        const auto w=static_cast<int>(iw*scale), h=static_cast<int>(ih*scale);
        dc.SetStretchBltMode(HALFTONE);
        image_.Draw(dc.GetSafeHdc(),(frame.Width()-w)/2,(frame.Height()-h)/2,w,h);
    }
    afx_msg void OnSize(UINT type,int w,int h) { CFrameWnd::OnSize(type,w,h); Invalidate(FALSE); }
    DECLARE_MESSAGE_MAP()
};
BEGIN_MESSAGE_MAP(PictureWindow,CFrameWnd)
    ON_WM_PAINT()
    ON_WM_SIZE()
END_MESSAGE_MAP()
} // namespace

void DeskWindow::loadPhotos() {
    photos_.DeleteAllItems();
    photoPaths_.clear();
    const auto directory=localDir_/L"참고 사진";
    std::error_code ec;
    std::filesystem::create_directories(directory,ec);
    try {
        for (const auto& folder:std::filesystem::directory_iterator(directory)) {
            if (!folder.is_directory()) continue;
            const auto title=readUtf8(folder.path()/L"title.txt");
            if (title.IsEmpty()) continue;
            const auto root=photos_.InsertItem(title,TVI_ROOT,TVI_SORT);
            photoPaths_.emplace(root,folder.path());
            for (const auto& entry:std::filesystem::directory_iterator(folder.path())) {
                if (!entry.is_regular_file() || entry.path().extension()!=L".jpg") continue;
                auto leafName=entry.path().filename().wstring();
                if (leafName.size()>37 && leafName[36]==L'_') leafName.erase(0,37);
                const auto leaf=photos_.InsertItem(leafName.c_str(),root,TVI_SORT);
                photoPaths_.emplace(leaf,entry.path());
            }
            photos_.Expand(root,TVE_EXPAND);
        }
    } catch (...) { status(L"참고 사진 목록을 불러오지 못했습니다."); }
}
void DeskWindow::addPhotoTitle() {
    CString title; photoTitle_.GetWindowText(title); title.Trim();
    if (title.IsEmpty()) { status(L"참고 사진 제목을 입력하고 +를 누르세요."); return; }
    try {
        const auto directory=localDir_/L"참고 사진"/newToken().GetString();
        std::filesystem::create_directories(directory);
        writeUtf8(directory/L"title.txt",title);
        photoTitle_.SetWindowText(L"");
        loadPhotos();
        for (const auto& [item,path]:photoPaths_) if (path==directory) { photos_.SelectItem(item); break; }
        status(L"제목을 저장했습니다. JPG 넣기를 눌러 사진을 추가하세요.");
    } catch (...) { status(L"참고 사진 제목을 저장하지 못했습니다."); }
}
void DeskWindow::attachPhoto() {
    auto item=photos_.GetSelectedItem();
    if (!item) { status(L"JPG를 넣을 제목을 먼저 선택하세요."); return; }
    if (auto parent=photos_.GetParentItem(item)) item=parent;
    const auto found=photoPaths_.find(item);
    if (found==photoPaths_.end()) return;
    CFileDialog picker(TRUE,L"jpg",nullptr,OFN_FILEMUSTEXIST|OFN_PATHMUSTEXIST,L"JPG 사진 (*.jpg;*.jpeg)|*.jpg;*.jpeg||",this);
    if (picker.DoModal()!=IDOK) return;
    try {
        const std::filesystem::path original(picker.GetPathName().GetString());
        std::ifstream file(original,std::ios::binary);
        if (file.get()!=0xff || file.get()!=0xd8) { status(L"선택한 파일이 JPG 사진이 아닙니다."); return; }
        CString name=original.stem().c_str();
        const auto safeName=name.Left(80)+L".jpg";
        const auto copyName=newToken()+L"_"+safeName;
        const auto saved=found->second/copyName.GetString();
        std::filesystem::copy_file(original,saved);
        auto leaf=photos_.InsertItem(safeName,item,TVI_SORT);
        photoPaths_.emplace(leaf,saved);
        photos_.Expand(item,TVE_EXPAND); photos_.SelectItem(leaf);
        status(L"JPG를 저장했습니다. 사진을 더블클릭하면 크게 볼 수 있습니다.");
    } catch (...) { status(L"JPG 파일을 복사하지 못했습니다."); }
}
void DeskWindow::showPhoto() {
    const auto item=photos_.GetSelectedItem();
    const auto found=photoPaths_.find(item);
    if (!item || found==photoPaths_.end() || !photos_.GetParentItem(item)) {
        status(L"크게 볼 JPG 사진을 선택하세요."); return;
    }
    auto window=std::make_unique<PictureWindow>();
    if (window->open(found->second,photos_.GetItemText(item),this)) window.release();
    else status(L"JPG 사진을 불러오지 못했습니다.");
}
void DeskWindow::chooseFolder() {
    ComPtr<IFileOpenDialog> picker;
    if (FAILED(CoCreateInstance(CLSID_FileOpenDialog,nullptr,CLSCTX_INPROC_SERVER,IID_PPV_ARGS(&picker)))) return;
    FILEOPENDIALOGOPTIONS options{};
    picker->GetOptions(&options); picker->SetOptions(options|FOS_PICKFOLDERS|FOS_FORCEFILESYSTEM);
    picker->SetTitle(L"바로가기 폴더를 선택하세요");
    if (FAILED(picker->Show(m_hWnd))) return;
    ComPtr<IShellItem> result;
    if (FAILED(picker->GetResult(&result))) return;
    CoString path;
    if (FAILED(result->GetDisplayName(SIGDN_FILESYSPATH,&path.value))) return;
    try {
        writeUtf8(localDir_/L"folder-shortcut.txt",path.text());
        status(L"바로가기 폴더를 저장했습니다.");
    } catch (...) { status(L"바로가기 폴더를 저장하지 못했습니다."); }
}
void DeskWindow::openFolder() {
    const auto path=readUtf8(localDir_/L"folder-shortcut.txt");
    if (path.IsEmpty()) { chooseFolder(); return; }
    std::error_code ec;
    if (!std::filesystem::is_directory(std::filesystem::path(path.GetString()),ec)) {
        status(L"등록한 폴더를 찾지 못했습니다. 바로가기 폴더를 다시 지정하세요."); return;
    }
    const auto result=ShellExecuteW(m_hWnd,L"explore",path,nullptr,nullptr,SW_SHOWNORMAL);
    if (reinterpret_cast<INT_PTR>(result)<=32)
        status(L"탐색기에서 지정 폴더를 열지 못했습니다.");
}

class DeskApplication final : public CWinApp {
    std::unique_ptr<DeskWindow> window_;
public:
    BOOL InitInstance() override {
        INITCOMMONCONTROLSEX controls{sizeof(INITCOMMONCONTROLSEX),ICC_DATE_CLASSES|ICC_TREEVIEW_CLASSES};
        InitCommonControlsEx(&controls);
        CWinApp::InitInstance();
        if (!AfxOleInit() || !AuthenticateDesk()) return FALSE;
        window_=std::make_unique<DeskWindow>();
        m_pMainWnd=window_.get();
        if (!window_->Create(nullptr,L"잡스타 업무일지",WS_OVERLAPPEDWINDOW,CRect(80,60,1300,880))) {
            m_pMainWnd=nullptr; return FALSE;
        }
        window_->ShowWindow(SW_SHOWMAXIMIZED); window_->UpdateWindow();
        return TRUE;
    }
};
DeskApplication application;
