#include <afxwin.h>
#include <afxdtctl.h>
#include <windowsx.h>
#include <afxcmn.h>
#include <afxdlgs.h>
#include <shlobj.h>
#include <shellapi.h>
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
#include <utility>
#include <regex>
#include "Defaults.h"
#include "Accounts.h"
#include "SheetRequest.h"
#include <future>
#include <thread>
#include "resource.h"

using Microsoft::WRL::Callback;
using Microsoft::WRL::ComPtr;
using namespace winrt::Windows::Data::Json;

namespace {
constexpr wchar_t kAppVersion[]=L"1.0.0";
constexpr wchar_t kBuildId[]=L"1.0.0-r2-DOGE0V";
constexpr wchar_t kPcProtocol[]=L"jobstar-id-date-v1";
constexpr wchar_t kList[] = L"/documentBox.aspx?id=FormBox";
constexpr wchar_t kNew[] = L"/Approval/Draft.aspx?mode=MQ%3d%3d&docid=MA%3d%3d&formId=NTg3";
constexpr wchar_t kDraftPrefix[] = L"/Approval/Draft.aspx?";
constexpr UINT kGo=100, kRefresh=110, kBack=120, kHome=130;
constexpr UINT kLoad=141, kSave=142, kSubmit=143, kStop=144, kDelay=145, kToggleWebPane=146;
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
CString webAppUrl(CString url) {
    url.Trim();
    const int suffix=url.FindOneOf(L"?#");
    if (suffix>=0) url.Truncate(suffix);
    if (url.Right(1)==L"/") url.Truncate(url.GetLength()-1);
    return url;
}
bool trustedWeb(const CString& url) {
    static const CString prefix=L"https://script.google.com/macros/s/";
    if (url.Left(prefix.GetLength())!=prefix || url.Right(5)!=L"/exec") return false;
    auto id=url.Mid(prefix.GetLength(),url.GetLength()-prefix.GetLength()-5);
    return !id.IsEmpty() && id.SpanIncluding(L"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_")==id;
}
bool validConnectionKey(const CString& key) {
    return key.GetLength()==64 && key.SpanIncluding(L"0123456789abcdef")==key;
}
bool validJobstarOrigin(const CString& origin) {
    static const std::wregex pattern(L"https?://[A-Za-z0-9][A-Za-z0-9.-]*(:[0-9]{1,5})?",
        std::regex_constants::icase);
    return std::regex_match(origin.GetString(),pattern);
}
bool validSpreadsheetId(const CString& value) {
    static const std::wregex pattern(L"[A-Za-z0-9_-]{1,255}");
    return std::regex_match(value.GetString(),pattern);
}
CString newDraftOrigin(const CString& address) {
    const int path=address.Find(kDraftPrefix);
    if (path<0 || address.FindOneOf(L"\r\n#")>=0 || address.GetLength()>=2047) return {};
    const auto origin=address.Left(path);
    if (!validJobstarOrigin(origin)) return {};
    const auto query=address.Mid(path+static_cast<int>(wcslen(kDraftPrefix)));
    int cursor=0;
    bool newDocument=false;
    while (cursor>=0) {
        const auto field=query.Tokenize(L"&",cursor);
        if (field.Left(6).CompareNoCase(L"docid=")!=0) continue;
        if (newDocument) return {};
        const auto id=field.Mid(6);
        if (id!=L"MA==" && id.CompareNoCase(L"MA%3D%3D")!=0) return {};
        newDocument=true;
    }
    return newDocument?origin:CString();
}

class DefaultUrlDialog final : public CDialog {
public:
    CString url;
    DefaultUrlDialog(CWnd* parent,const CString& current):CDialog(IDD_DEFAULT_URL,parent),url(current) {}
    BOOL OnInitDialog() override {
        CDialog::OnInitDialog();
        SetDlgItemText(IDC_DEFAULT_URL,url);
        SendDlgItemMessage(IDC_DEFAULT_URL,EM_LIMITTEXT,2048,0);
        return TRUE;
    }
    void OnOK() override {
        CString input;
        GetDlgItemText(IDC_DEFAULT_URL,input);
        input.Trim();
        if (!httpAddress(input) || input.FindOneOf(L" \t\r\n")>=0) {
            AfxMessageBox(L"http:// 또는 https://로 시작하는 주소를 입력하세요.");
            return;
        }
        url=input;
        CDialog::OnOK();
    }
};

constexpr std::array<int,3> kDelaySeconds{5,10,20};

class ApplyDelayDialog final : public CDialog {
public:
    int seconds;
    ApplyDelayDialog(CWnd* parent,int current):CDialog(IDD_APPLY_DELAY,parent),seconds(current) {}
    BOOL OnInitDialog() override {
        CDialog::OnInitDialog();
        for (int i=0;i<static_cast<int>(kDelaySeconds.size());++i) {
            CString text; text.Format(L"%d초 (%dS)",kDelaySeconds[i],kDelaySeconds[i]);
            SendDlgItemMessage(IDC_APPLY_DELAY,CB_ADDSTRING,0,reinterpret_cast<LPARAM>(text.GetString()));
            if (kDelaySeconds[i]==seconds) SendDlgItemMessage(IDC_APPLY_DELAY,CB_SETCURSEL,i);
        }
        return TRUE;
    }
    void OnOK() override {
        const auto selected=SendDlgItemMessage(IDC_APPLY_DELAY,CB_GETCURSEL);
        if (selected<0 || selected>=static_cast<LRESULT>(kDelaySeconds.size())) return;
        seconds=kDelaySeconds[static_cast<size_t>(selected)];
        CDialog::OnOK();
    }
};

class MappingButton final : public CButton {
    bool red_{};
public:
    void highlight(bool red) {
        if (red_==red) return;
        red_=red;
        if (GetSafeHwnd()) Invalidate(FALSE);
    }
    void DrawItem(LPDRAWITEMSTRUCT item) override {
        RECT bounds=item->rcItem;
        if (red_) {
            const auto brush=CreateSolidBrush(RGB(180,20,30));
            ::FillRect(item->hDC,&bounds,brush);
            DeleteObject(brush);
        } else {
            UINT state=DFCS_BUTTONPUSH;
            if (item->itemState&ODS_SELECTED) state|=DFCS_PUSHED;
            DrawFrameControl(item->hDC,&bounds,DFC_BUTTON,state);
        }
        CString label; GetWindowText(label);
        const auto color=SetTextColor(item->hDC,red_?RGB(255,255,255):GetSysColor(COLOR_BTNTEXT));
        const auto mode=SetBkMode(item->hDC,TRANSPARENT);
        ::DrawTextW(item->hDC,label.GetString(),label.GetLength(),&bounds,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
        SetBkMode(item->hDC,mode);
        SetTextColor(item->hDC,color);
        if (item->itemState&ODS_FOCUS) { InflateRect(&bounds,-3,-3); DrawFocusRect(item->hDC,&bounds); }
    }
};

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
    std::future<SheetResponse> sheetResponse_;
    CFont font_;
    CButton load_, stop_, save_, submit_, delay_, settings_, toggleWebPane_;
    bool webPaneCollapsed_{};
    static constexpr int kCollapsedPaneWidth=124;
    int applyDelaySeconds_=5;
    MappingButton mappingButton_;
    bool mappingMissing_{}, mappingFlash_{}, mappingCheckPending_{};
    CStatic status_;
    bool stopRequested_{};
    CStatic sheetDateLabel_;
    CDateTimeCtrl sheetDate_;
    int leftPercent_=27, rightSplitPercent_=71, dragging_=-1;
    int splitterAt(CPoint point) {
        CRect client; GetClientRect(&client);
        const int width=client.Width();
        if (point.y<29 || point.y>client.bottom-28) return -1;
        if (width<714) return -1;
        const int first=std::clamp(width*leftPercent_/100,238,width-476);
        const int second=std::clamp(width*rightSplitPercent_/100,first+238,width-238);
        if (abs(point.x-first)<=5) return 0;
        if (!webPaneCollapsed_ && abs(point.x-second)<=5) return 1;
        return -1;
    }
    CString defaultKey(int pane) const {
        CString key; key.Format(L"Pane%d",pane+1); return key;
    }
    CString defaultUrl(int pane,const CString& fallback) const {
        CString result;
        const auto path=localDir_/L"browser-defaults.ini";
        const auto n=GetPrivateProfileStringW(L"URLs",defaultKey(pane),fallback,
            result.GetBuffer(2049),2049,path.c_str());
        result.ReleaseBuffer(static_cast<int>(n));
        return httpAddress(result)?result:fallback;
    }
    void editDefaultUrl(int pane) {
        auto& p=panes_[pane];
        CString current; p.address.GetWindowText(current);
        DefaultUrlDialog dialog(this,httpAddress(current)?current:p.initial);
        if (dialog.DoModal()!=IDOK) return;
        const auto path=localDir_/L"browser-defaults.ini";
        if (!WritePrivateProfileStringW(L"URLs",defaultKey(pane),dialog.url,path.c_str())) {
            status(L"기본 주소를 저장하지 못했습니다."); return;
        }
        p.initial=dialog.url;
        p.address.SetWindowText(dialog.url);
        p.view->Navigate(dialog.url);
        status(L"이 창의 기본 주소를 저장했습니다.");
    }

    CString draftUrl_, spreadsheetId_, worklogAccount_;
    CString jobstarOrigin_=JOBSTAR_ORIGIN;
    CString webUrl_=kWebDefault, key_, editor_, draftNonce_;
    CString operation_, operationToken_, operationDate_, operationDoc_;
    Reply rpcReply_, draftReply_;
    bool webUrlConfigured_{}, closing_{}, bindingNew_{}, busy_{}, draftNavigating_{};
    ULONGLONG deadline_{};
    CString waitStage_;
    bool draftPolling_{};

    void status(const CString& message) { if (status_.GetSafeHwnd()) status_.SetWindowText(message); }
    CString source(int pane) {
        CoString url;
        if (panes_[pane].view) panes_[pane].view->get_Source(&url.value);
        return url.text();
    }
    bool webSource() {
        return webUrlConfigured_ && webAppUrl(source(2))==webUrl_;
    }
    static constexpr ULONGLONG kListRefreshMs=10ULL*60*1000;
    ULONGLONG nextListRefresh_{};
    UINT64 listNavigationId_{};
    bool listNavigating_{}, refreshingList_{};

    bool listSource() {
        const auto url=source(0);
        const CString prefix=jobstarOrigin_+L"/documentBox.aspx";
        if (url.Left(prefix.GetLength()).CompareNoCase(prefix)!=0) return false;
        const auto suffix=url.Mid(prefix.GetLength());
        return suffix.IsEmpty() || suffix[0]==L'?' || suffix[0]==L'#';
    }
    void refreshIdleList(ULONGLONG now) {
        if (!nextListRefresh_ || now<nextListRefresh_ || listNavigating_ || refreshingList_ ||
            busy_ || draftNavigating_ || sheetCalendarOpen_ || autoDatePending_ || webDatePending_ ||
            !IsWindowEnabled() || GetCapture() || !panes_[0].view || !listSource()) return;
        LASTINPUTINFO input{sizeof(LASTINPUTINFO)};
        if (!GetLastInputInfo(&input) || GetTickCount()-input.dwTime<30000) return;

        nextListRefresh_=now+kListRefreshMs;
        refreshingList_=true;
        if (FAILED(panes_[0].view->Reload())) {
            refreshingList_=false;
            status(L"1번 창을 자동 새로고침하지 못했습니다.");
        }
    }
    bool draftSource() {
        const auto url=source(1);
        const CString prefix=jobstarOrigin_+kDraftPrefix;
        return url.Left(prefix.GetLength()).CompareNoCase(prefix)==0;
    }
    SYSTEMTIME pendingWebDate_{}, calendarOpenedDate_{};
    bool webDatePending_{}, autoDatePending_{}, sheetCalendarOpen_{}, syncingDate_{}, clickedCalendarDay_{};
    CString displayedDate_, displayedNumber_;

    CString previousDraftNumber_, lastAppliedNumber_, unsavedDate_, unsavedNumber_, unsavedRevision_;
    JsonArray pendingRow_;
    CString reopeningNumber_;
    bool openingFromList_{}, loadingDraftList_{};
    JsonArray reopeningRow_;

    static constexpr wchar_t kCalendarBridge[]=LR"JS(
        (() => {
            if (window!==window.top || location.origin!=='https://script.google.com' ||
                !/^\/macros\/s\/[\w-]+\/exec$/.test(location.pathname)) return;
            window.addEventListener('message',event=>{
                const data=event.data;
                const isContent=/^https:\/\/(?:script|[a-z0-9-]+-script)\.googleusercontent\.com$/i.test(event.origin);
                if (!event.source || event.source===window || !isContent || !window.chrome?.webview) return;
                if (data?.event==='jobstar-desktop-ready') {
                    event.source.postMessage({event:'jobstar-desktop-attached'},event.origin);
                    return;
                }
                if (data?.event==='jobstar-connection-export') {
                    window.chrome.webview.postMessage(JSON.stringify(data));
                    return;
                }
                if (['jobstar-date-committed','jobstar-draft-action'].includes(data?.event) &&
                    /^\d{4}-\d{2}-\d{2}$/.test(data.date))
                    window.chrome.webview.postMessage(JSON.stringify(data));
            });
        })();
    )JS";

    void receiveWebDate(ICoreWebView2WebMessageReceivedEventArgs* args) {
        if (closing_) return;
        CoString sourceUrl, raw;
        if (FAILED(args->get_Source(&sourceUrl.value)) || FAILED(args->TryGetWebMessageAsString(&raw.value)) || !raw.value) return;
        const auto exec=webAppUrl(sourceUrl.text());
        if (!trustedWeb(exec) || exec!=webAppUrl(source(2))) return;
        try {
            const auto message=JsonObject::Parse(raw.value);
            const auto event=message.GetNamedString(L"event",L"");
            const bool exporting=event==L"jobstar-connection-export";
            if (!exporting && (!webSource() ||
                (event!=L"jobstar-date-committed" && event!=L"jobstar-draft-action"))) return;
            if (from(message.GetNamedString(L"accountId",L""))!=worklogAccount_) {
                webDatePending_=false;
                status(L"3번 창의 웹앱 ID와 PC 프로그램 실행 ID를 같게 맞춰 주세요.");
                return;
            }
            if (exporting) {
                if (busy_ || connectionResult_ || !IsWindowEnabled()) {
                    status(L"현재 작업이나 설정 창을 닫고 내보내기를 다시 눌러 주세요.");
                    return;
                }
                if (message.GetNamedString(L"buildId",L"")!=kBuildId) {
                    status(L"PC와 3번 창의 빌드 번호를 같게 맞춰 주세요.");
                    return;
                }
                const DeskConnection value{exec,jobstarOrigin_,from(message.GetNamedString(L"key",L"")),
                    draftUrl_,from(message.GetNamedString(L"spreadsheetId",L""))};
                if (!validConnectionKey(value.key) || !validSpreadsheetId(value.spreadsheetId)) {
                    status(L"웹앱에서 전달한 시트 ID 또는 PC 연결 키가 올바르지 않습니다.");
                    return;
                }
                verifyDeskConnection(value,[this](CString error) {
                    if (!error.IsEmpty()) status(L"내보내기 실패 · "+error);
                });
                return;
            }
            const auto date=from(message.GetNamedString(L"date",L""));
            static const std::wregex day(L"[0-9]{4}-[0-9]{2}-[0-9]{2}");
            if (!std::regex_match(date.GetString(),day)) return;
            SYSTEMTIME selected{};
            selected.wYear=static_cast<WORD>(_wtoi(date.Left(4)));
            selected.wMonth=static_cast<WORD>(_wtoi(date.Mid(5,2)));
            selected.wDay=static_cast<WORD>(_wtoi(date.Right(2)));
            FILETIME checked{};
            if (selected.wYear<1900 || !SystemTimeToFileTime(&selected,&checked)) return;
            if (event==L"jobstar-draft-action") {
                const auto action=message.GetNamedString(L"action",L"");
                if (action!=L"save" && action!=L"submit") return;
                if (busy_ || webDatePending_ || autoDatePending_ || draftNavigating_) {
                    status(L"2번 창의 기안 준비가 끝난 뒤 다시 눌러 주세요.");
                    return;
                }
                SYSTEMTIME current{};
                if (sheetDate_.GetTime(&current)!=GDT_VALID || current.wYear!=selected.wYear ||
                    current.wMonth!=selected.wMonth || current.wDay!=selected.wDay) {
                    status(L"2번과 3번 창에서 같은 날짜의 기안을 먼저 불러와 주세요.");
                    return;
                }
                startDay(action==L"save"?L"save":L"submit");
                return;
            }
            pendingWebDate_=selected;
            webDatePending_=true;
            status(L"3번 창에서 선택한 날짜 "+date+L"의 문서번호를 조회할 예정입니다.");
        } catch (...) {}
    }
    std::function<void(CString)> connectionResult_;
    bool connectionVerified_{};

    void finish(const CString& message) {
        busy_=false; bindingNew_=false;
        reopeningNumber_.Empty(); openingFromList_=false; loadingDraftList_=false;
        deadline_=0;
        rpcReply_=nullptr; draftReply_=nullptr;
        sheetResponse_={};
        draftNonce_.Empty(); operation_.Empty();
        status(message);
        for (auto* button:{&load_,&save_,&submit_}) button->EnableWindow(TRUE);
        sheetDate_.EnableWindow(TRUE);
        if (connectionResult_) {
            auto done=std::move(connectionResult_);
            connectionResult_=nullptr;
            const bool verified=connectionVerified_;
            connectionVerified_=false;
            done(verified?CString():message);
        }
    }
    void started() {
        busy_=true; deadline_=GetTickCount64()+45000;
        for (auto* button:{&load_,&save_,&submit_}) button->EnableWindow(FALSE);
        sheetDate_.EnableWindow(FALSE);
    }
    void startDay(const CString& command,bool refreshDraft=false,bool selectedCalendarDay=false) {
        if (busy_) return;
        if (command!=L"test" && !panes_[1].view) { status(L"2번 기안 창이 열릴 때까지 기다려 주세요."); return; }
        if (!webUrlConfigured_) {
            status(L"설정에서 웹앱의 /exec 주소를 저장해 주세요."); return;
        }
        if (key_.IsEmpty()) {
            status(L"설정에서 PC 연결 키를 확인해 주세요."); return;
        }
        if (draftNavigating_ && command!=L"test") { status(L"기안 화면이 열릴 때까지 기다려 주세요."); return; }
        SYSTEMTIME selected{};
        if (command!=L"test" && sheetDate_.GetTime(&selected)!=GDT_VALID) {
            status(L"2번 창 위에서 조회 날짜를 선택해 주세요.");
            return;
        }
        CString date;
        date.Format(L"%04u-%02u-%02u",static_cast<unsigned>(selected.wYear),
            static_cast<unsigned>(selected.wMonth),static_cast<unsigned>(selected.wDay));
        if (command==L"submit" && AfxMessageBox(date+L" 업무일지를 상신할까요?",MB_YESNO|MB_ICONQUESTION)!=IDYES) {
            status(L"상신을 취소했습니다.");
            return;
        }
        const CString resetNumber=command==L"load" && selectedCalendarDay && date==displayedDate_
            ? displayedNumber_:CString();
        stopRequested_=false;
        started();
        rpc(request(command==L"test"?L"dailyCheck":L"dailyGet",date),[this,command,refreshDraft,resetNumber](const JsonObject& data) {
            if (command==L"test") {
                if (ok(data)) { connectionVerified_=true; finish(L"연결 확인 완료 · PC/웹앱 "+CString(kBuildId)+L" · ID별 시트 조회 성공"); connectionVerified_=false; }
                return;
            }
            handleDay(data,command,refreshDraft,resetNumber);
        });
    }
    JsonObject request(const wchar_t* action,const CString& date) {
        JsonObject out;
        put(out,L"action",action); put(out,L"date",date); put(out,L"token",newToken());
        return out;
    }
    void rpc(JsonObject data,Reply callback) {
        if (!webUrlConfigured_ || !validConnectionKey(key_)) {
            finish(L"설정에서 Apps Script 주소와 PC 연결 키를 확인하세요.");
            return;
        }
        const auto action=data.GetNamedString(L"action",L"");
        waitStage_=action==L"dailyGet" ? L"Google 시트의 날짜별 문서번호 조회" : L"Google 시트 직접 연결";
        status(waitStage_+L" 중입니다.");
        put(data,L"key",key_);
        put(data,L"accountId",worklogAccount_);
        put(data,L"protocol",kPcProtocol);
        put(data,L"appVersion",kAppVersion);
        put(data,L"buildId",kBuildId);
        if (!spreadsheetId_.IsEmpty()) put(data,L"spreadsheetId",spreadsheetId_);
        rpcReply_=[this,callback=std::move(callback)](const JsonObject& reply) {
            if (reply.GetNamedBoolean(L"ok",false)) {
                const auto serverProtocol=reply.GetNamedString(L"protocol",L"");
                const auto loginId=from(reply.GetNamedString(L"accountId",L""));
                if (serverProtocol!=kPcProtocol) {
                    finish(L"PC 연결 주소가 이전 배포를 사용 중입니다. AUTO.gs를 반영해 새 버전으로 배포하고 /exec 주소를 확인하세요.");
                    return;
                }
                if (reply.GetNamedString(L"appVersion",L"")!=kAppVersion) {
                    finish(L"PC와 웹앱의 버전이 다릅니다. PC "+CString(kAppVersion)+L"과 같은 웹앱을 배포하세요.");
                    return;
                }
                const auto deployedBuild=from(reply.GetNamedString(L"buildId",L"표시 없음"));
                if (deployedBuild!=kBuildId) {
                    finish(L"빌드 불일치 · PC "+CString(kBuildId)+L" / 배포 웹앱 "+deployedBuild);
                    return;
                }
                if (loginId!=worklogAccount_) {
                    finish(L"서버가 확인한 ID와 PC 프로그램 실행 ID가 다릅니다.");
                    return;
                }
            }
            if (!spreadsheetId_.IsEmpty() && reply.GetNamedBoolean(L"ok",false) &&
                !reply.GetNamedBoolean(L"spreadsheetVerified",false)) {
                finish(L"시트 ID를 검증하려면 AUTO.gs를 반영하고 웹앱을 다시 배포해 주세요.");
                return;
            }
            callback(reply);
        };
        deadline_=GetTickCount64()+45000;
        try {
            std::packaged_task<SheetResponse()> task([url=std::wstring(webUrl_.GetString()),
                body=winrt::to_string(data.Stringify())]() mutable {
                return PostSheetRequest(url,std::move(body));
            });
            sheetResponse_=task.get_future();
            std::thread(std::move(task)).detach();
        } catch (...) { finish(L"Google 시트 요청을 시작하지 못했습니다."); }
    }
    bool ok(const JsonObject& data) {
        if (data.GetNamedBoolean(L"ok",false)) return true;
        const auto error=from(data.GetNamedString(L"code",L""));
        if (error==L"APP_BUILD_MISMATCH") finish(L"빌드 불일치 · PC "+CString(kBuildId)+L" / 배포 웹앱 "+from(data.GetNamedString(L"buildId",L"표시 없음")));
        else if (error==L"APP_VERSION_MISMATCH") finish(L"버전 불일치 · PC "+CString(kAppVersion)+L" / 웹앱 "+from(data.GetNamedString(L"appVersion",L"미확인")));
        else if (error==L"PC_PROTOCOL_MISMATCH") finish(L"PC와 웹앱의 조회 버전이 다릅니다. 최신 소스를 함께 적용해 주세요.");
        else if (error==L"ACCOUNT_MISMATCH") finish(L"PC 프로그램 실행 ID와 웹앱 ID, 해당 ID의 PC 연결 키를 확인해 주세요.");
        else if (error==L"BRIDGE") finish(L"Apps Script를 새 버전으로 배포한 뒤 웹앱을 새로고침하세요.");
        else if (error==L"UNAUTHORIZED" || error==L"KEY_NOT_CONFIGURED") finish(L"PC와 Apps Script의 연결 키를 확인하세요.");
        else if (error==L"SPREADSHEET_MISMATCH") finish(L"설정의 스프레드시트 ID와 Apps Script의 JOBSTAR_SPREADSHEET_ID가 다릅니다.");
        else if (error==L"DAILY_TAB_MISSING") finish(L"등록한 스프레드시트에 일자별 업무일지 탭이 없습니다.");
        else if (error==L"SAVE_FIRST") finish(L"이 날짜의 최신 기안을 먼저 저장하세요.");
        else if (error==L"ROW_CHANGED") finish(L"시트 내용 또는 처리 상태가 바뀌었습니다. 날짜를 다시 불러오세요.");
        else finish(L"업무일지 연결 오류 "+error);
        return false;
    }
    void draftScript(const CString& code,Reply callback,bool editor=false) {
        if (!draftSource() || draftNavigating_ || (editor && editor_.IsEmpty())) { finish(L"가운데 기안 수정 화면과 편집기 파일을 확인하세요."); return; }
        draftNonce_=newToken();
        waitStage_=L"가운데 기안 화면의 입력 또는 위치 확인";
        CString js=L"(async()=>{const n='"+draftNonce_+L"';const post=x=>{window.__jobstarDraftReply={nonce:n,...x};};try{\n";
        if (editor) js+=editor_+L"\n";
        js+=code+L"\n}catch(e){post({ok:false,error:String(e?.message||e)});}})();";
        draftReply_=std::move(callback);
        deadline_=GetTickCount64()+45000;
        if (FAILED(panes_[1].view->ExecuteScript(js,nullptr))) finish(L"기안 화면을 읽지 못했습니다.");
    }
    void pollSheetReply() {
        if (!rpcReply_ || !sheetResponse_.valid() ||
            sheetResponse_.wait_for(std::chrono::seconds(0))!=std::future_status::ready) return;
        try {
            const auto response=sheetResponse_.get();
            if (!response.error.empty()) { finish(response.error.c_str()); return; }
            const auto result=JsonObject::Parse(winrt::to_hstring(response.json));
            auto callback=std::move(rpcReply_);
            rpcReply_=nullptr;
            callback(result);
        } catch (...) { finish(L"Google 시트 응답을 처리하지 못했습니다."); }
    }
    void pollDraftReply() {
        if (draftPolling_ || !draftReply_ || !draftSource()) return;
        const auto nonce=draftNonce_;
        const CString script=L"(()=>{const x=window.__jobstarDraftReply;if(!x||x.nonce!=="+quoted(nonce)+
            L")return null;delete window.__jobstarDraftReply;return x;})();";
        draftPolling_=true;
        auto callback=Callback<ICoreWebView2ExecuteScriptCompletedHandler>(
            [this,nonce](HRESULT hr,LPCWSTR json) -> HRESULT {
                draftPolling_=false;
                if (closing_ || !draftReply_ || FAILED(hr) || !json || nonce!=draftNonce_ || !draftSource()) return S_OK;
                try {
                    const auto value=JsonValue::Parse(json);
                    if (value.ValueType()!=JsonValueType::Object) return S_OK;
                    auto reply=std::move(draftReply_); draftReply_=nullptr;
                    reply(value.GetObject());
                } catch (...) { finish(L"기안 화면 응답을 처리하지 못했습니다."); }
                return S_OK;
            });
        if (FAILED(panes_[1].view->ExecuteScript(script,callback.Get()))) draftPolling_=false;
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

    void updateMappingIndicator() {
        if (!draftSource() || draftNavigating_ || editor_.IsEmpty()) {
            mappingMissing_=mappingFlash_=false;
            mappingButton_.highlight(false);
            return;
        }
        if (mappingMissing_) mappingFlash_=!mappingFlash_;
        else mappingFlash_=false;
        mappingButton_.highlight(mappingFlash_);
        if (busy_ || mappingCheckPending_) return;
        const auto page=source(1);
        CString js=L"(()=>{try{\n"+editor_+L"\nconst m=templateMapper();const saved="+from(mappings().Stringify())+
            L";if(!Object.prototype.hasOwnProperty.call(saved,m.key))return false;"
            L"try{m.resolve(saved[m.key]);return true;}catch(e){return false;}}catch(e){return null;}})();";
        mappingCheckPending_=true;
        const auto result=panes_[1].view->ExecuteScript(js,
            Callback<ICoreWebView2ExecuteScriptCompletedHandler>([this,page](HRESULT hr,LPCWSTR value) -> HRESULT {
                mappingCheckPending_=false;
                if (closing_ || busy_ || draftNavigating_ || source(1)!=page || FAILED(hr) || !value) return S_OK;
                if (wcscmp(value,L"false")==0) mappingMissing_=true;
                else if (wcscmp(value,L"true")==0) {
                    mappingMissing_=mappingFlash_=false; mappingButton_.highlight(false);
                }
                return S_OK;
            }).Get());
        if (FAILED(result)) mappingCheckPending_=false;
    }

    void chooseMapping() {
        if (busy_ || !draftSource()) { status(L"가운데에서 편집 가능한 기안문서를 먼저 열어 주세요."); return; }
        started();
        status(L"① 날짜 → ② 보수내용 → ③ 업무내용 및 슈퍼비전 순서로 클릭하세요. Esc로 취소합니다.");
        const CString js=L"const m=templateMapper();m.clearMarks();const positions=[];const previous=("+
            from(mappings().Stringify())+L")[m.key];"
            L"const showPrevious=()=>{if(previous){try{m.resolve(previous);previous.positions.forEach((p,i)=>m.mark(p,i+1,true));}catch{}}};"
            L"showPrevious();try{for(const field of ['date','repair','work']){const position=await m.pick(field);"
            L"positions.push(position);m.mark(position,positions.length);}"
            L"const saved={key:m.key,name:m.name,positions};m.resolve(saved);post({ok:true,mapping:saved});"
            L"}catch(e){m.clearMarks();showPrevious();throw e;}";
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
            mappingMissing_=mappingFlash_=false;
            mappingButton_.highlight(false);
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
    void apply(const JsonArray& row,const CString& number,bool unlinked=false) {
        JsonObject values=entry(row);
        put(values,L"docNo",number);
        CString delayValue, waitMessage;
        delayValue.Format(L"%d",applyDelaySeconds_*1000);
        waitMessage.Format(L"2번째 창에 대입 중입니다. %d초 기다린 뒤 항목별 반영을 확인합니다.",applyDelaySeconds_);
        status(waitMessage);
        CString js=documentJS()+L"const a="+from(values.Stringify())+
            L";const isCurrent=()=>form()&&label()===a.docNo;"
            L"if(!isCurrent())throw Error('문서번호와 양식명을 확인하세요.');"+mappingJS()+
            L"await applyAndVerifyDraft({...a,mapping},isCurrent,"+delayValue+L");post({ok:true});";
        draftScript(js,[this,row,number,unlinked](const JsonObject& result) {
            if (!result.GetNamedBoolean(L"ok",false)) { finish(from(result.GetNamedString(L"error",L"입력 오류"))); return; }
            if (unlinked) {
                unsavedDate_=column(row,0);
                unsavedRevision_=column(row,5);
                unsavedNumber_=lastAppliedNumber_=number;
                finish(L"대입 완료 · 저장 전 새 기안 · 문서번호 "+number);
                MessageBox(L"대입 완료",L"잡스타 업무일지",MB_OK|MB_ICONINFORMATION);
                return;
            }
            auto data=request(L"dailyAck",column(row,0));
            put(data,L"revision",column(row,5)); put(data,L"docNo",number);
            rpc(data,[this,row,number](const JsonObject& ack) {
                if (!ok(ack)) return;
                lastAppliedNumber_=displayedNumber_=number;
                displayedDate_=column(row,0);
                finish(L"지정한 위치에 대입 확인 완료 · 문서번호 "+number);
                MessageBox(L"대입 완료", L"잡스타 업무일지", MB_OK | MB_ICONINFORMATION);
            });
        },true);
        if (busy_) deadline_=GetTickCount64()+70000+applyDelaySeconds_*1000;
    }
    void newDraft(const JsonArray& row) {
        const auto current=source(1);
        const auto currentOrigin=newDraftOrigin(current);
        const CString target=!currentOrigin.IsEmpty() && currentOrigin.CompareNoCase(jobstarOrigin_)==0 ? current :
            (draftUrl_.IsEmpty()?jobstarOrigin_+kNew:draftUrl_);
        unsavedDate_.Empty(); unsavedNumber_.Empty(); unsavedRevision_.Empty();
        previousDraftNumber_=lastAppliedNumber_;
        auto open=[this,row,target]() {
            if (stopRequested_) { finish(L"새 기안을 열기 전에 중지했습니다."); return; }
            bindingNew_=true;
            pendingRow_=row;
            deadline_=GetTickCount64()+45000;
            status(L"새 문서번호를 받기 위해 2번 창을 다시 여는 중입니다.");
            if (FAILED(panes_[1].view->Navigate(target))) finish(L"새 기안 화면을 열지 못했습니다.");
        };
        if (!draftSource()) { open(); return; }
        draftScript(documentJS()+L"post({ok:true,number:label()});",
            [this,open](const JsonObject& result) {
                const auto number=from(result.GetNamedString(L"number",L""));
                if (!number.IsEmpty()) previousDraftNumber_=number;
                open();
            });
    }
    void useOpenDraft(const JsonArray& row,bool fresh=false) {
        const CString previous=fresh?previousDraftNumber_:CString();
        draftScript(documentJS()+
            L"const p=new URLSearchParams(location.search);if(p.get('docid')!=='MA=='||!p.get('formId'))"
            L"throw Error('연결하려는 양식의 새 기안 화면을 열어 주세요.');"
            L"const previous="+quoted(previous)+L",former="+quoted(row.Size()>15?column(row,15):CString())+L";"
            L"for(let n=0;n<40;n++){if(form()&&label()&&label()!==previous&&label()!==former&&window.se?.getPublishingHtml)break;"
            L"await new Promise(r=>setTimeout(r,250));}"
            L"if(!form()||!label()||label()===previous||label()===former||!window.se?.getPublishingHtml)"
            L"throw Error('새 문서번호를 확인하지 못했습니다. 양식함에서 새 기안을 열어 주세요.');"+
            (row.Size()?mappingJS():CString())+L"post({ok:true,number:label()});",
            [this,row](const JsonObject& info) {
                if (!info.GetNamedBoolean(L"ok",false)) { finish(from(info.GetNamedString(L"error",L"새 기안 화면을 확인하세요."))); return; }
                if (stopRequested_) { finish(L"기안에 입력하기 전에 중지했습니다."); return; }
                const auto number=from(info.GetNamedString(L"number"));
                if (!row.Size()) {
                    finish(L"이 날짜에 업무일지가 없습니다. 빈 새 기안 · 문서번호 "+number);
                    return;
                }
                apply(row,number,true);
            },true);
    }
    void verifyReopenedDraft() {
        const auto number=reopeningNumber_;
        draftScript(documentJS()+L"const expected="+quoted(number)+L";"
            L"for(let n=0;n<40;n++){if(form()&&label()&&window.se?.getPublishingHtml&&document.querySelector('#btnTmpSave'))break;"
            L"await new Promise(r=>setTimeout(r,250));}"
            L"post({ok:form()&&label()===expected&&Boolean(window.se?.getPublishingHtml&&document.querySelector('#btnTmpSave'))});",
            [this,number](const JsonObject& info) {
                if (stopRequested_) { finish(L"기안에 입력하기 전에 중지했습니다."); return; }
                if (!info.GetNamedBoolean(L"ok",false)) {
                    finish(L"문서번호 "+number+L"의 수정 화면을 확인해 주세요."); return;
                }
                const auto url=source(1);
                if (newDraftOrigin(url).IsEmpty() && draftSource())
                    WritePrivateProfileStringW(L"DraftEditUrls",number,url,(localDir_/L"browser-defaults.ini").c_str());
                const auto row=reopeningRow_;
                reopeningNumber_.Empty();
                apply(row,number);
            });
    }
    void findDraftInList() {
        const auto number=reopeningNumber_;
        const auto prefix=jobstarOrigin_+kDraftPrefix;
        openingFromList_=true;
        CString js=LR"JS(
            (() => {
                const docNo=)JS"+quoted(number)+LR"JS(;
                const prefix=)JS"+quoted(prefix)+LR"JS(;
                const rows=[...document.querySelectorAll('tr')].filter(row =>
                    [...row.cells].some(cell => {
                        const value=cell.textContent.trim();
                        return value===docNo || /^문서\s*No\s*[:：]\s*/i.test(value) &&
                            value.replace(/^문서\s*No\s*[:：]\s*/i,'')===docNo;
                    }));
                const links=rows.flatMap(row=>[...row.querySelectorAll('a[href]')])
                    .map(link=>link.href)
                    .filter(url=>url.startsWith(prefix) && !/^(?:MA==|0)$/.test(new URL(url).searchParams.get('docid')||'0'));
                const unique=[...new Set(links)];
                return unique.length===1 ? unique[0] : '';
            })()
        )JS";
        const auto result=panes_[0].view->ExecuteScript(js,
            Callback<ICoreWebView2ExecuteScriptCompletedHandler>(
                [this,number](HRESULT hr,LPCWSTR json) -> HRESULT {
                    if (closing_ || !openingFromList_ || reopeningNumber_!=number) return S_OK;
                    openingFromList_=false;
                    if (stopRequested_) { finish(L"수정 화면을 열기 전에 중지했습니다."); return S_OK; }
                    CString target;
                    try {
                        if (SUCCEEDED(hr) && json) target=from(JsonValue::Parse(json).GetString());
                    } catch (...) {}
                    const CString prefix=jobstarOrigin_+kDraftPrefix;
                    if (target.Left(prefix.GetLength()).CompareNoCase(prefix)!=0 ||
                        !newDraftOrigin(target).IsEmpty() || FAILED(panes_[1].view->Navigate(target))) {
                        finish(L"기안함에서 문서번호 "+number+L"의 수정 화면을 한 번 열어 주세요.");
                    }
                    return S_OK;
                }).Get());
        if (FAILED(result)) finish(L"1번 창의 기안함에서 문서를 찾지 못했습니다.");
    }
    void reopenDraft(const JsonArray& row,const CString& number) {
        static const std::wregex digits(L"[0-9]{1,30}");
        if (!std::regex_match(number.GetString(),digits)) {
            finish(L"스프레드시트의 잡스타 문서번호 형식을 확인해 주세요."); return;
        }
        unsavedDate_.Empty(); unsavedNumber_.Empty(); unsavedRevision_.Empty();
        reopeningNumber_=number;
        reopeningRow_=row;
        status(L"문서번호 "+number+L"의 수정 화면을 불러오는 중입니다.");
        const auto prefs=localDir_/L"browser-defaults.ini";
        CString target;
        const auto count=GetPrivateProfileStringW(L"DraftEditUrls",number,L"",target.GetBuffer(2048),2048,prefs.c_str());
        target.ReleaseBuffer(static_cast<int>(count));
        const CString prefix=jobstarOrigin_+kDraftPrefix;
        if (target.Left(prefix.GetLength()).CompareNoCase(prefix)==0 && newDraftOrigin(target).IsEmpty()) {
            if (FAILED(panes_[1].view->Navigate(target))) finish(L"저장된 수정 화면 주소를 열지 못했습니다.");
            return;
        }
        const auto list=jobstarOrigin_+L"/documentBox.aspx?id=DraftBox";
        if (!panes_[0].view) { finish(L"1번 창이 준비될 때까지 기다려 주세요."); return; }
        if (source(0).CompareNoCase(list)==0 && !listNavigating_) { findDraftInList(); return; }
        loadingDraftList_=true;
        if (FAILED(panes_[0].view->Navigate(list))) finish(L"1번 창의 기안함을 열지 못했습니다.");
    }
    void handleDay(const JsonObject& reply,const CString& command,bool refreshDraft,const CString& resetNumber) {
        if (command==L"load" && stopRequested_) {
            finish(L"기안에 입력하기 전에 중지했습니다."); return;
        }
        if (!ok(reply)) return;
        const auto value=reply.GetNamedValue(L"daily",JsonValue::CreateNullValue());
        if (value.ValueType()==JsonValueType::Null) {
            if (command==L"load" && panes_[1].view && validJobstarOrigin(jobstarOrigin_) &&
                jobstarOrigin_.Find(L".invalid")<0)
                newDraft(JsonArray());
            else finish(L"선택 날짜의 업무일지가 없습니다.");
            return;
        }
        const auto row=value.GetArray();
        if (row.Size()<11) { finish(L"일자별 업무일지 응답 형식이 다릅니다."); return; }
        const auto number=column(row,6);
        const auto state=column(row,10);
        if (state==L"상신 완료" || state==L"결과 확인 필요" || state.Find(L"진행 중")>=0) {
            finish(L"잡스타 상태 · "+state); return;
        }
        if (command==L"load") {
            if (!resetNumber.IsEmpty()) {
                if (number!=resetNumber || !draftSource()) {
                    finish(L"기존 기안의 문서번호가 바뀌었습니다. 날짜를 다시 불러와 주세요.");
                    return;
                }
                draftScript(documentJS()+L"post({number:label()});",[this,row,number](const JsonObject& current) {
                    if (stopRequested_ || from(current.GetNamedString(L"number",L""))!=number) {
                        finish(L"현재 기안의 문서번호를 확인해 주세요."); return;
                    }
                    auto reset=request(L"dailyResetDraft",column(row,0));
                    put(reset,L"docNo",number);
                    put(reset,L"revision",column(row,5));
                    rpc(reset,[this](const JsonObject& result) {
                        if (!ok(result)) return;
                        displayedDate_.Empty();
                        displayedNumber_.Empty();
                        const auto next=result.GetNamedValue(L"daily",JsonValue::CreateNullValue());
                        if (next.ValueType()!=JsonValueType::Array) {
                            finish(L"새 기안 정보를 확인하지 못했습니다."); return;
                        }
                        newDraft(next.GetArray());
                    });
                });
                return;
            }
            if (number.IsEmpty()) {
                if (!column(row,8).IsEmpty()) { finish(L"시트에 기안 연결 대기가 있습니다. 기존 문서를 먼저 확인하세요."); return; }
                if (!panes_[1].view) { finish(L"가운데 브라우저를 준비 중입니다."); return; }
                if (jobstarOrigin_.CompareNoCase(JOBSTAR_ORIGIN)==0 && jobstarOrigin_.Find(L".invalid")>=0) {
                    finish(L"설정에서 잡스타 서버 주소를 저장해 주세요."); return;
                }
                const auto current=source(1);
                if (!refreshDraft && lastAppliedNumber_.IsEmpty() && draftSource() &&
                    !newDraftOrigin(current).IsEmpty())
                    useOpenDraft(row);
                else newDraft(row);
            } else {
                if (!draftSource() || !newDraftOrigin(source(1)).IsEmpty()) {
                    reopenDraft(row,number);
                    return;
                }
                draftScript(documentJS()+L"post({number:label()});",[this,row,number](const JsonObject& info) {
                    if (from(info.GetNamedString(L"number",L""))!=number) { reopenDraft(row,number); return; }
                    reopeningNumber_=number;
                    reopeningRow_=row;
                    verifyReopenedDraft();
                });
            }
        } else {
            if (command==L"save" && number.IsEmpty() && column(row,8).IsEmpty() &&
                column(row,0)==unsavedDate_ && column(row,5)==unsavedRevision_ && !unsavedNumber_.IsEmpty()) {
                verifyAndDispatch(row,command,unsavedNumber_);
                return;
            }
            if (number.IsEmpty() || column(row,5)!=column(row,7)) { finish(L"이 날짜의 최신 내용을 먼저 기안에 반영하세요."); return; }
            verifyAndDispatch(row,command);
        }
    }
    void verifyAndDispatch(const JsonArray& row,const CString& command,const CString& unlinked=CString()) {
        const auto number=unlinked.IsEmpty()?column(row,6):unlinked;
        const auto values=from(entry(row).Stringify());
        CString js=documentJS()+mappingJS()+L"if(!form()||label()!=="+quoted(number)+L") throw Error('선택 날짜와 기안 문서번호가 다릅니다.');"
            L"const result=await editDocument({..."+values+L",mapping,apply:false});post({ok:Object.values(result).every(Boolean)});";
        draftScript(js,[this,row,command,number,unlinked](const JsonObject& reply) {
            if (!reply.GetNamedBoolean(L"ok",false)) { finish(from(reply.GetNamedString(L"error",L"화면의 기안과 시트 내용이 다릅니다."))); return; }
            if (!unlinked.IsEmpty()) {
                auto claim=request(L"dailyClaim",column(row,0));
                const auto token=from(claim.GetNamedString(L"token"));
                put(claim,L"revision",column(row,5));
                rpc(claim,[this,row,number,token](const JsonObject& claimed) {
                    if (!ok(claimed)) return;
                    auto bind=request(L"dailyBind",column(row,0));
                    put(bind,L"token",token); put(bind,L"docNo",number);
                    rpc(bind,[this,row,number](const JsonObject& bound) {
                        if (!ok(bound)) return;
                        auto ack=request(L"dailyAck",column(row,0));
                        put(ack,L"docNo",number); put(ack,L"revision",column(row,5));
                        rpc(ack,[this,row,number](const JsonObject& result) {
                            if (!ok(result)) return;
                            auto linked=row;
                            linked.SetAt(6,JsonValue::CreateStringValue(winrt::hstring(number.GetString())));
                            verifyAndDispatch(linked,L"save");
                        });
                    });
                });
                return;
            }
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
        const auto date=operationDate_, number=operationDoc_;
        auto data=request(L"dailyEnd",date);
        put(data,L"token",operationToken_); put(data,L"docNo",operationDoc_);
        data.SetNamedValue(L"success",JsonValue::CreateBooleanValue(success));
        rpc(data,[this,success,command,date,number](const JsonObject& result) {
            if (!ok(result)) return;
            if (!success) finish(L"잡스타 결과를 확인해 주세요. 자동 재시도하지 않습니다.");
            else if (command==L"submit") finish(L"상신 완료");
            else {
                displayedDate_=date;
                displayedNumber_=number;
                finish(L"저장 완료 · 기안을 확인한 뒤 상신 버튼을 눌러 주세요.");
            }
        });
    }
    void installBrowserHandlers(int i) {
        auto& view=panes_[i].view;
        EventRegistrationToken ignored{};
        if (i==0) {
            view->add_NewWindowRequested(Callback<ICoreWebView2NewWindowRequestedEventHandler>(
                [this](ICoreWebView2*,ICoreWebView2NewWindowRequestedEventArgs* args) -> HRESULT {
                    if (closing_ || !panes_[1].view) return S_OK;
                    CoString uri;
                    if (FAILED(args->get_Uri(&uri.value))) return S_OK;
                    const CString target=uri.text();
                    const CString prefix=jobstarOrigin_+kDraftPrefix;
                    if (target.Left(prefix.GetLength()).CompareNoCase(prefix)!=0) return S_OK;
                    if (busy_) {
                        status(L"현재 기안 처리가 끝나면 다시 기안을 눌러 주세요.");
                        return args->put_Handled(TRUE);
                    }
                    if (FAILED(panes_[1].view->Navigate(target))) {
                        status(L"2번 창에서 기안을 열지 못했습니다.");
                        return S_OK;
                    }
                    return args->put_Handled(TRUE);
                }).Get(),&ignored);
        }
        view->add_SourceChanged(Callback<ICoreWebView2SourceChangedEventHandler>(
            [this,i](ICoreWebView2*,ICoreWebView2SourceChangedEventArgs*) -> HRESULT {
                if (!closing_) {
                    const auto url=source(i);
                    panes_[i].address.SetWindowText(url);
                    if (i==0 && jobstarOrigin_.CompareNoCase(JOBSTAR_ORIGIN)==0) {
                        const int path=url.Find(L"/documentBox.aspx?");
                        if (path>0 && validJobstarOrigin(url.Left(path))) jobstarOrigin_=url.Left(path);
                    }
                }
                return S_OK;
            }).Get(),&ignored);
        view->add_NavigationStarting(Callback<ICoreWebView2NavigationStartingEventHandler>(
            [this,i](ICoreWebView2*,ICoreWebView2NavigationStartingEventArgs* args) -> HRESULT {
                CoString uri;
                args->get_Uri(&uri.value);
                if (!httpAddress(uri.text()) && uri.text()!=L"about:blank") { args->put_Cancel(TRUE); return S_OK; }
                if (i==0) {
                    args->get_NavigationId(&listNavigationId_);
                    listNavigating_=true;
                }
                if (i==1) draftNavigating_=true;
                if (i==2) webDatePending_=false;
                return S_OK;
            }).Get(),&ignored);
        view->add_NavigationCompleted(Callback<ICoreWebView2NavigationCompletedEventHandler>(
            [this,i](ICoreWebView2*,ICoreWebView2NavigationCompletedEventArgs* args) -> HRESULT {
                if (closing_) return S_OK;
                if (i==0) {
                    UINT64 navigationId{};
                    args->get_NavigationId(&navigationId);
                    if (navigationId!=listNavigationId_) return S_OK;
                    listNavigating_=false;
                    const bool automatic=refreshingList_;
                    refreshingList_=false;
                    BOOL success=FALSE;
                    args->get_IsSuccess(&success);
                    const bool inList=listSource();
                    nextListRefresh_=inList ? GetTickCount64()+kListRefreshMs : 0;
                    if (loadingDraftList_) {
                        loadingDraftList_=false;
                        if (success && inList) findDraftInList();
                        else finish(L"기안함을 열지 못했습니다. 1번 창의 로그인 상태를 확인해 주세요.");
                    }
                    if (automatic && (!success || !inList) && !busy_)
                        status(L"1번 창의 잡스타 로그인 또는 연결 상태를 확인해 주세요.");
                }
                if (i==1) {
                    draftNavigating_=false;
                    if (bindingNew_) {
                        BOOL success=FALSE;
                        args->get_IsSuccess(&success);
                        if (success && draftSource()) {
                            bindingNew_=false;
                            useOpenDraft(pendingRow_,true);
                        }
                        else finish(L"새 기안을 연결하지 못했습니다. 로그인 상태와 연결 대기 행을 확인해 주세요.");
                    } else if (!reopeningNumber_.IsEmpty() && !loadingDraftList_ && !openingFromList_) {
                        BOOL success=FALSE;
                        args->get_IsSuccess(&success);
                        if (success && draftSource()) verifyReopenedDraft();
                        else finish(L"저장된 문서의 수정 화면을 열지 못했습니다.");
                    }
                }
                return S_OK;
            }).Get(),&ignored);
        if (i==2) {
            view->add_WebMessageReceived(Callback<ICoreWebView2WebMessageReceivedEventHandler>(
                [this](ICoreWebView2*,ICoreWebView2WebMessageReceivedEventArgs* args) -> HRESULT {
                    receiveWebDate(args);
                    return S_OK;
                }).Get(),&ignored);
        }
        if (i==1) {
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
                                    if (i==2) {
                                        const HRESULT registered=panes_[i].view->AddScriptToExecuteOnDocumentCreated(kCalendarBridge,
                                            Callback<ICoreWebView2AddScriptToExecuteOnDocumentCreatedCompletedHandler>(
                                                [this](HRESULT registration,LPCWSTR) -> HRESULT {
                                                    if (closing_) return S_OK;
                                                    if (FAILED(registration)) status(L"3번 창 날짜 연동을 초기화하지 못했습니다.");
                                                    return panes_[2].view->Navigate(panes_[2].initial);
                                                }).Get());
                                        if (FAILED(registered)) {
                                            status(L"3번 창 날짜 연동을 등록하지 못했습니다.");
                                            panes_[2].view->Navigate(panes_[2].initial);
                                        }
                                    } else panes_[i].view->Navigate(panes_[i].initial);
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

    void layout() {
        if (!load_.GetSafeHwnd()) return;
        CRect bounds; GetClientRect(&bounds);
        const int width=bounds.Width(), height=bounds.Height();
        if (width<714 || height<365) return;
        const int split1=std::clamp(width*leftPercent_/100,238,width-476);
        const int split2=webPaneCollapsed_ ? width-kCollapsedPaneWidth :
            std::clamp(width*rightSplitPercent_/100,split1+238,width-238);
        const int panelTop=height-64;
        const int xs[]={0,split1,split2,width};
        auto move=[](CWnd& control,int x,int y,int w,int h) { control.MoveWindow(x,y,(std::max)(1,w),h); };
        for (int i=0;i<3;i++) {
            auto& p=panes_[i];
            const int left=xs[i]+6, right=xs[i+1]-6, area=right-left;
            if (i==2) {
                const int show=webPaneCollapsed_?SW_HIDE:SW_SHOWNA;
                for (CWnd* item:std::array<CWnd*,6>{&p.label,&p.back,&p.refresh,&p.home,&p.address,&p.go})
                    item->ShowWindow(show);
                move(settings_,right-49,4,49,23);
                move(toggleWebPane_,right-110,4,58,23);
                if (webPaneCollapsed_) {
                    if (p.controller) p.controller->put_IsVisible(FALSE);
                    continue;
                }
            }
            move(p.label,left,6,area-(i==2?112:0),22);
            if (i==1) { move(p.label,left,6,area-87,22); move(mappingButton_,right-84,4,84,23); }
            move(p.back,left,29,27,27); move(p.refresh,left+29,29,35,27);
            move(p.home,left+66,29,42,27); move(p.address,left+110,29,area-151,27);
            move(p.go,right-39,29,39,27);
            if (i==1) {
                move(sheetDateLabel_,left,66,66,21);
                move(sheetDate_,left+68,62,140,26);
            }
            if (p.controller) {
                const bool aboveActions=i==2 || (i==1 && webPaneCollapsed_);
                RECT surface={left,i==1?94:62,right,aboveActions?panelTop-6:height-30};
                p.controller->put_Bounds(surface);
                p.controller->put_IsVisible(TRUE);
            }
        }
        const int left=(webPaneCollapsed_?split1:split2)+6;
        const int widthRight=(webPaneCollapsed_?split2:width)-left-6;
        const std::array<CButton*,5> actions{&load_,&stop_,&save_,&submit_,&delay_};
        for (int i=0;i<5;i++) {
            const int start=widthRight*i/5, end=widthRight*(i+1)/5;
            move(*actions[i],left+start,panelTop,end-start-(i<4?3:0),29);
        }
        move(status_,8,height-25,width-16,22);
    }
    void verifyDeskConnection(const DeskConnection& value,std::function<void(CString)> done) {
        const CString ini((localDir_/L"browser-defaults.ini").c_str());
        const auto oldUrl=webUrl_, oldKey=key_, oldSpreadsheet=spreadsheetId_;
        const bool oldConfigured=webUrlConfigured_;
        webUrl_=value.url;
        key_=value.key;
        spreadsheetId_=value.spreadsheetId;
        webUrlConfigured_=true;
        connectionResult_=[this,ini,value,oldUrl,oldKey,oldSpreadsheet,oldConfigured,done=std::move(done)](CString error) {
            if (error.IsEmpty() && !SaveDeskConnection(ini,value))
                error=L"연결은 성공했지만 설정을 저장하지 못했습니다.";
            if (!error.IsEmpty()) {
                webUrl_=oldUrl;
                key_=oldKey;
                spreadsheetId_=oldSpreadsheet;
                webUrlConfigured_=oldConfigured;
            } else {
                jobstarOrigin_=value.origin;
                draftUrl_=value.draftUrl;
                webDatePending_=false;
                autoDatePending_=false;
                clickedCalendarDay_=false;
                if (panes_[2].view && !webSource()) panes_[2].view->Navigate(value.url);
                status(L"연결 확인 완료 · 설정을 저장했습니다.");
            }
            done(error);
        };
        startDay(L"test");
    }
    void go(int i) {
        if (i!=0 && busy_) { status(L"현재 처리가 끝난 뒤 이동하세요."); return; }
        CString url; panes_[i].address.GetWindowText(url); url.Trim();
        if (!httpAddress(url)) { status(L"http:// 또는 https://로 시작하는 주소를 입력하세요."); return; }
        const auto exec=webAppUrl(url);
        if (i==2 && trustedWeb(exec) && (!webUrlConfigured_ || exec!=webUrl_)) {
            if (!panes_[2].view) { status(L"3번 창이 준비될 때까지 기다려 주세요."); return; }
            if (SUCCEEDED(panes_[2].view->Navigate(exec)))
                status(L"3번 창 관리자 화면에서 내보내기를 눌러 이 주소를 연결하세요.");
            return;
        }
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
        if (id==kToggleWebPane) {
            webPaneCollapsed_=!webPaneCollapsed_;
            toggleWebPane_.SetWindowText(webPaneCollapsed_?L"펼치기":L"접기");
            layout();
            return TRUE;
        }
        if (id==kDelay) {
            if (busy_) { status(L"현재 작업이 끝난 뒤 딜레이를 변경하세요."); return TRUE; }
            ApplyDelayDialog dialog(this,applyDelaySeconds_);
            if (dialog.DoModal()==IDOK) {
                CString seconds; seconds.Format(L"%d",dialog.seconds);
                const auto path=localDir_/L"browser-defaults.ini";
                if (WritePrivateProfileStringW(L"Timing",L"ApplyDelaySeconds",seconds,path.c_str())) {
                    applyDelaySeconds_=dialog.seconds;
                    status(L"대입 딜레이를 "+seconds+L"초로 저장했습니다.");
                } else status(L"딜레이 설정을 저장하지 못했습니다.");
            }
            return TRUE;
        }
        if (id==kStop) {
            clickedCalendarDay_=false;
            autoDatePending_=false;
            webDatePending_=false;
            stopRequested_=true;
            status(busy_ ? L"중지를 요청했습니다. 이미 시작된 편집·저장·상신은 결과를 확인합니다."
                         : L"진행 중인 작업이 없습니다.");
            return TRUE;
        }
        if (id==kLoad || id==kSave || id==kSubmit) {
            clickedCalendarDay_=false;
            autoDatePending_=false;
            webDatePending_=false;
            startDay(id==kLoad?L"load":id==kSave?L"save":L"submit");
            return TRUE;
        }
        if (id==158) { chooseMapping(); return TRUE; }
        if (id==157) {
            if (busy_) status(L"현재 기안 처리가 끝난 뒤 계정 설정을 열어 주세요.");
            else {
                const CString ini((localDir_/L"browser-defaults.ini").c_str());
                const DeskConnection active{webUrlConfigured_?webUrl_:CString(),jobstarOrigin_,key_,draftUrl_,spreadsheetId_};
                DeskConnection displayed=active;
                ReadDeskConnection(ini,displayed);
                const auto result=EditDeskAccounts(this,&displayed,[&,this](DeskConnection value,std::function<void(CString)> done) {
                    value.url=webAppUrl(value.url);
                    value.spreadsheetId.Trim();
                    value.origin=displayed.origin;
                    value.draftUrl=displayed.draftUrl;
                    value.key.Trim();
                    if (value.url.IsEmpty() && displayed.url.IsEmpty() && value.key.IsEmpty() &&
                        value.spreadsheetId.IsEmpty()) { done({}); return; }
                    if (!trustedWeb(value.url)) { done(L"Google Apps Script 웹앱의 /exec 주소를 입력하세요."); return; }
                    if (!validSpreadsheetId(value.spreadsheetId)) {
                        done(L"스프레드시트 주소의 /d/와 다음 / 사이에 있는 ID를 입력하세요."); return;
                    }
                    if (value.url!=displayed.url && value.key==displayed.key) {
                        done(L"웹앱 주소가 바뀌었습니다. 새 웹앱의 PC 연결 키를 입력하세요."); return;
                    }
                    if (value.key.IsEmpty() && value.url==displayed.url) value.key=displayed.key;
                    if (!validConnectionKey(value.key)) { done(L"이 웹앱의 64자리 PC 연결 키를 입력하세요."); return; }
                    verifyDeskConnection(value,std::move(done));
                });

                if (result==IDC_TEST_CONNECTION) {
                    if (active.url!=displayed.url || active.origin!=displayed.origin || active.key!=displayed.key || active.spreadsheetId!=displayed.spreadsheetId)
                        status(L"프로그램을 다시 열고 저장된 연결을 확인해 주세요.");
                    else startDay(L"test");
                }
            }
            return TRUE;
        }
        for (int i=0;i<3;i++) {
            auto& p=panes_[i];
            if (id!=kRefresh+i && id!=kBack+i && id!=kHome+i) continue;
            if (!p.view || (i==1 && busy_)) return TRUE;
            if (id==kRefresh+i) p.view->Reload();
            else if (id==kBack+i) p.view->GoBack();
            else editDefaultUrl(i);
            return TRUE;
        }
        return CFrameWnd::OnCommand(w,l);
    }
    static LRESULT CALLBACK calendarClick(HWND window,UINT message,WPARAM w,LPARAM l,
                                           UINT_PTR subclass,DWORD_PTR ref) {
        if (message==WM_LBUTTONUP) {
            MCHITTESTINFO hit{};
            hit.cbSize=sizeof(hit);
            hit.pt={GET_X_LPARAM(l),GET_Y_LPARAM(l)};
            if (::SendMessageW(window,MCM_HITTEST,0,reinterpret_cast<LPARAM>(&hit))==MCHT_CALENDARDATE)
                reinterpret_cast<DeskWindow*>(ref)->clickedCalendarDay_=true;
        }
        if (message==WM_NCDESTROY) RemoveWindowSubclass(window,calendarClick,subclass);
        return DefSubclassProc(window,message,w,l);
    }
    BOOL OnNotify(WPARAM w,LPARAM l,LRESULT* result) override {
        const auto* notice=reinterpret_cast<const NMHDR*>(l);
        if (notice && notice->hwndFrom==sheetDate_.GetSafeHwnd() && !syncingDate_) {
            if (notice->code==DTN_DROPDOWN) {
                sheetCalendarOpen_=true;
                calendarOpenedDate_={};
                sheetDate_.GetTime(&calendarOpenedDate_);
                clickedCalendarDay_=false;
                const auto month=reinterpret_cast<HWND>(sheetDate_.SendMessage(DTM_GETMONTHCAL));
                if (month) SetWindowSubclass(month,calendarClick,1,reinterpret_cast<DWORD_PTR>(this));
            }
            if (notice->code==DTN_CLOSEUP) {
                sheetCalendarOpen_=false;
                SYSTEMTIME selected{};
                const bool valid=sheetDate_.GetTime(&selected)==GDT_VALID;
                const bool changed=valid && (selected.wYear!=calendarOpenedDate_.wYear ||
                    selected.wMonth!=calendarOpenedDate_.wMonth || selected.wDay!=calendarOpenedDate_.wDay);
                autoDatePending_=valid && (autoDatePending_ || clickedCalendarDay_ || changed);
            }
            if (notice->code==DTN_DATETIMECHANGE) {
                const auto* change=reinterpret_cast<const NMDATETIMECHANGE*>(notice);
                autoDatePending_=change->dwFlags==GDT_VALID;
            }
        }
        return CFrameWnd::OnNotify(w,l,result);
    }
    afx_msg int OnCreate(LPCREATESTRUCT cs) {
        if (CFrameWnd::OnCreate(cs)==-1) return -1;
        worklogAccount_=DeskLoginId();
        worklogAccount_.Trim();
        worklogAccount_.MakeLower();
        const auto directory=programDir();
        WCHAR local[32768]{};
        if (!GetEnvironmentVariableW(L"LOCALAPPDATA",local,32768)) wcscpy_s(local,L".");
        localDir_=std::filesystem::path(local)/L"JobstarDesk";
        std::error_code ec;
        std::filesystem::create_directories(localDir_,ec);
        const auto prefs=localDir_/L"browser-defaults.ini";
        const auto storedDelay=static_cast<int>(GetPrivateProfileIntW(L"Timing",L"ApplyDelaySeconds",5,prefs.c_str()));
        if (std::find(kDelaySeconds.begin(),kDelaySeconds.end(),storedDelay)!=kDelaySeconds.end())
            applyDelaySeconds_=storedDelay;
        editor_=readUtf8(directory/L"scripts"/L"editor.js");
        try {
            const auto contents=readUtf8(directory/L"jobstar-pc.json");
            if (!contents.IsEmpty()) {
                const auto config=JsonObject::Parse(contents.GetString());
                auto origin=from(config.GetNamedString(L"jobstarOrigin",L""));
                origin.Trim();
                if (origin.Right(1)==L"/") origin.Truncate(origin.GetLength()-1);
                if (validJobstarOrigin(origin)) jobstarOrigin_=origin;
                const auto url=webAppUrl(from(config.GetNamedString(L"url",L"")));
                auto key=from(config.GetNamedString(L"key",L""));
                key.Trim();
                if (trustedWeb(url)) { webUrl_=url; webUrlConfigured_=true; }
                if (validConnectionKey(key)) key_=key;
            }
        } catch (...) {}
        DeskConnection saved;
        if (ReadDeskConnection(CString(prefs.c_str()),saved) && trustedWeb(saved.url)) {
            webUrl_=saved.url;
            if (validJobstarOrigin(saved.origin) && saved.origin.CompareNoCase(JOBSTAR_ORIGIN)!=0) jobstarOrigin_=saved.origin;
            if (validSpreadsheetId(saved.spreadsheetId)) spreadsheetId_=saved.spreadsheetId;
            if (newDraftOrigin(saved.draftUrl)==saved.origin) draftUrl_=saved.draftUrl;
            key_=validConnectionKey(saved.key)?saved.key:CString();
            webUrlConfigured_=true;
        }
        font_.CreatePointFont(90,L"맑은 고딕");
        const DWORD child=WS_CHILD|WS_VISIBLE;
        const auto rect=CRect(0,0,1,1);
        const wchar_t* names[]={L"잡스타 문서 목록",L"업무일지 기안",L"모바일 업무일지 웹앱"};
        const CString urls[]={jobstarOrigin_+kList,L"about:blank",webUrl_};
        for (int i=0;i<3;i++) {
            auto& p=panes_[i]; p.initial=(i==2 && webUrlConfigured_) ? webUrl_ : defaultUrl(i,urls[i]);
            if (i==0 && jobstarOrigin_.CompareNoCase(JOBSTAR_ORIGIN)==0) {
                const int path=p.initial.Find(L'/',p.initial.Find(L"://")+3);
                const auto candidate=path<0?p.initial:p.initial.Left(path);
                if (validJobstarOrigin(candidate)) jobstarOrigin_=candidate;
            }
            p.label.Create(names[i],child,rect,this);
            p.address.Create(child|WS_BORDER|WS_TABSTOP|ES_AUTOHSCROLL,rect,this,200+i);
            p.address.SetWindowText(p.initial);
            p.back.Create(L"‹",child|WS_TABSTOP,rect,this,kBack+i);
            p.refresh.Create(L"갱신",child|WS_TABSTOP,rect,this,kRefresh+i);
            p.home.Create(L"기본",child|WS_TABSTOP,rect,this,kHome+i);
            p.go.Create(L"이동",child|WS_TABSTOP,rect,this,kGo+i);
            for (CWnd* item:std::array<CWnd*,6>{&p.label,&p.address,&p.back,&p.refresh,&p.home,&p.go}) item->SetFont(&font_);
        }
        sheetDateLabel_.Create(L"조회 날짜",child,rect,this);
        sheetDateLabel_.SetFont(&font_);
        sheetDate_.Create(child|WS_TABSTOP|DTS_SHORTDATEFORMAT,rect,this,159);
        sheetDate_.SetFont(&font_);
        sheetDate_.SetFormat(L"yyyy-MM-dd");
        SYSTEMTIME today{};
        GetLocalTime(&today);
        sheetDate_.SetTime(&today);
        mappingButton_.Create(L"입력 위치 지정",child|WS_TABSTOP|BS_OWNERDRAW,rect,this,158);
        mappingButton_.SetFont(&font_);
        settings_.Create(L"설정",child|WS_TABSTOP,rect,this,157);
        settings_.SetFont(&font_);
        toggleWebPane_.Create(L"접기",child|WS_TABSTOP,rect,this,kToggleWebPane);
        toggleWebPane_.SetFont(&font_);
        load_.Create(L"대입하기",child|WS_TABSTOP,rect,this,kLoad);
        stop_.Create(L"중지",child|WS_TABSTOP,rect,this,kStop);
        save_.Create(L"저장",child|WS_TABSTOP,rect,this,kSave);
        submit_.Create(L"상신",child|WS_TABSTOP,rect,this,kSubmit);
        delay_.Create(L"딜레이",child|WS_TABSTOP,rect,this,kDelay);
        status_.Create(L"브라우저를 준비하고 있습니다.",child|SS_LEFTNOWORDWRAP,rect,this);
        for (CWnd* item:std::array<CWnd*,6>{&load_,&stop_,&save_,&submit_,&delay_,&status_})
            item->SetFont(&font_);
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
        updateMappingIndicator();
        if (busy_) { pollSheetReply(); pollDraftReply(); }
        if (busy_ && now>=deadline_) {
            if (!operation_.IsEmpty()) completeOperation(false);
            else finish(waitStage_+L" 응답 시간이 지났습니다.");
        }
        if (!busy_ && !draftNavigating_ && !sheetCalendarOpen_ && IsWindowEnabled()) {
            if (webDatePending_) {
                webDatePending_=false;
                syncingDate_=true;
                autoDatePending_=sheetDate_.SetTime(&pendingWebDate_)!=FALSE;
                clickedCalendarDay_=autoDatePending_;
                syncingDate_=false;
            }
            if (autoDatePending_) {
                autoDatePending_=false;
                const bool clicked=std::exchange(clickedCalendarDay_,false);
                startDay(L"load",true,clicked);
            }
        }
        refreshIdleList(now);
    }
    afx_msg BOOL OnSetCursor(CWnd* window,UINT hit,UINT message) {
        CPoint point; GetCursorPos(&point); ScreenToClient(&point);
        if (dragging_>=0 || splitterAt(point)>=0) { SetCursor(LoadCursor(nullptr,IDC_SIZEWE)); return TRUE; }
        return CFrameWnd::OnSetCursor(window,hit,message);
    }
    afx_msg void OnLButtonDown(UINT flags,CPoint point) {
        dragging_=splitterAt(point);
        if (dragging_>=0) { SetCapture(); return; }
        CFrameWnd::OnLButtonDown(flags,point);
    }
    afx_msg void OnMouseMove(UINT flags,CPoint point) {
        if (dragging_<0) { CFrameWnd::OnMouseMove(flags,point); return; }
        CRect client; GetClientRect(&client);
        if (client.Width()<300) return;
        const int minimum=(23800+client.Width()-1)/client.Width();
        const int percent=point.x*100/client.Width();
        if (dragging_==0) leftPercent_=std::clamp(percent,minimum,(std::max)(minimum,rightSplitPercent_-minimum));
        else rightSplitPercent_=std::clamp(percent,(std::min)(100-minimum,leftPercent_+minimum),100-minimum);
        layout();
    }
    afx_msg void OnLButtonUp(UINT flags,CPoint point) {
        if (dragging_<0) { CFrameWnd::OnLButtonUp(flags,point); return; }
        dragging_=-1; ReleaseCapture();
    }
    afx_msg void OnCaptureChanged(CWnd* window) { dragging_=-1; CFrameWnd::OnCaptureChanged(window); }
    afx_msg void OnDestroy() {
        closing_=true; KillTimer(1);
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
    ON_WM_SETCURSOR()
    ON_WM_LBUTTONDOWN()
    ON_WM_MOUSEMOVE()
    ON_WM_LBUTTONUP()
    ON_WM_CAPTURECHANGED()
END_MESSAGE_MAP()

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
        if (!window_->Create(nullptr,L"잡스타 업무일지 "+CString(kBuildId),WS_OVERLAPPEDWINDOW,CRect(80,60,1300,880))) {
            m_pMainWnd=nullptr; return FALSE;
        }
        window_->ShowWindow(SW_SHOWMAXIMIZED); window_->UpdateWindow();
        return TRUE;
    }
};
DeskApplication application;
