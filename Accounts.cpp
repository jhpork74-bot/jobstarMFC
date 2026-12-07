#include "Accounts.h"
#include "resource.h"
#include <bcrypt.h>
#include <wincred.h>
#include <array>
#include <memory>
#include <vector>
#include <cstring>

namespace {
constexpr wchar_t kJob[]=L"JobstarDesk/Jobstar";
constexpr wchar_t kGoogle[]=L"JobstarDesk/Google";
constexpr wchar_t kConnection[]=L"JobstarDesk/PCConnection";
constexpr wchar_t kDesk[]=L"JobstarDesk/Startup";
constexpr ULONG kIterations=600000;
constexpr DWORD kVerifierVersion=1;

struct FreeCredential {
    void operator()(CREDENTIALW* item) const noexcept {
        if (!item) return;
        if (item->CredentialBlob && item->CredentialBlobSize)
            SecureZeroMemory(item->CredentialBlob,item->CredentialBlobSize);
        CredFree(item);
    }
};
using Credential=std::unique_ptr<CREDENTIALW,FreeCredential>;
struct ReadResult { Credential record; DWORD error; };
ReadResult read(const wchar_t* name) {
    PCREDENTIALW value=nullptr;
    if (CredReadW(name,CRED_TYPE_GENERIC,0,&value)) return {Credential(value),ERROR_SUCCESS};
    return {nullptr,GetLastError()};
}
bool write(const wchar_t* target,const CString& user,const void* data,DWORD length) {
    CREDENTIALW info{};
    info.Type=CRED_TYPE_GENERIC;
    info.TargetName=const_cast<LPWSTR>(target);
    info.UserName=const_cast<LPWSTR>(user.GetString());
    info.CredentialBlob=static_cast<LPBYTE>(const_cast<void*>(data));
    info.CredentialBlobSize=length;
    info.Persist=CRED_PERSIST_LOCAL_MACHINE;
    return CredWriteW(&info,0)!=FALSE;
}
bool readable(const ReadResult& result) {
    return result.error==ERROR_SUCCESS || result.error==ERROR_NOT_FOUND;
}
struct Password {
    CString text;
    ~Password() {
        const auto length=text.GetLength();
        if (length) {
            SecureZeroMemory(text.GetBuffer(length),static_cast<size_t>(length)*sizeof(wchar_t));
            text.ReleaseBuffer(0);
        }
    }
};
struct Verifier {
    DWORD version=kVerifierVersion;
    std::array<UCHAR,16> salt{};
    std::array<UCHAR,32> hash{};
};
bool derive(const CString& password,const Verifier& record,std::array<UCHAR,32>& result) {
    BCRYPT_ALG_HANDLE provider=nullptr;
    if (BCryptOpenAlgorithmProvider(&provider,BCRYPT_SHA256_ALGORITHM,nullptr,BCRYPT_ALG_HANDLE_HMAC_FLAG)<0) return false;
    const auto outcome=BCryptDeriveKeyPBKDF2(provider,
        reinterpret_cast<PUCHAR>(const_cast<LPWSTR>(password.GetString())),
        static_cast<ULONG>(password.GetLength()*sizeof(wchar_t)),
        const_cast<PUCHAR>(record.salt.data()),static_cast<ULONG>(record.salt.size()),
        kIterations,result.data(),static_cast<ULONG>(result.size()),0);
    BCryptCloseAlgorithmProvider(provider,0);
    return outcome>=0;
}
bool verify(const CREDENTIALW& credential,const CString& user,const CString& password) {
    if (!credential.UserName || user.Compare(credential.UserName)!=0 ||
        credential.CredentialBlobSize!=sizeof(Verifier)) return false;
    Verifier stored;
    memcpy(&stored,credential.CredentialBlob,sizeof(stored));
    if (stored.version!=kVerifierVersion) return false;
    std::array<UCHAR,32> actual{};
    const bool calculated=derive(password,stored,actual);
    unsigned different=0;
    for (size_t i=0;i<actual.size();i++) different|=actual[i]^stored.hash[i];
    SecureZeroMemory(actual.data(),actual.size());
    return calculated && different==0;
}
CString userOf(const ReadResult& value) {
    return value.record && value.record->UserName ? value.record->UserName : L"";
}
bool saveSite(const wchar_t* target,const ReadResult& previous,const CString& user,const Password& password) {
    const auto unchanged=user==userOf(previous) && password.text.IsEmpty();
    if (unchanged) return true;
    if (user.IsEmpty()) return false;
    if (!password.text.IsEmpty())
        return write(target,user,password.text.GetString(),static_cast<DWORD>(password.text.GetLength()*sizeof(wchar_t)));
    if (!previous.record) return false;
    return write(target,user,previous.record->CredentialBlob,previous.record->CredentialBlobSize);
}
void limit(CDialog& dialog,UINT id,UINT max) { dialog.SendDlgItemMessage(id,EM_LIMITTEXT,max,0); }

class AccountDialog final : public CDialog {
    ReadResult job_=read(kJob), google_=read(kGoogle), desk_=read(kDesk);
    const DeskConnection* connection_;
    bool checking_{};
    std::function<void(DeskConnection,std::function<void(CString)>)> checkConnection_;
public:
    AccountDialog(CWnd* parent,const DeskConnection* connection,std::function<void(DeskConnection,std::function<void(CString)>)> checkConnection)
        :CDialog(IDD_ACCOUNTS,parent),connection_(connection),checkConnection_(std::move(checkConnection)) {}
    BOOL OnCommand(WPARAM w,LPARAM l) override {
        if (LOWORD(w)==IDC_SHOW_PC_KEY && HIWORD(w)==BN_CLICKED && connection_ && !checking_) {
            auto* key=GetDlgItem(IDC_PC_KEY);
            const bool visible=IsDlgButtonChecked(IDC_SHOW_PC_KEY)==BST_CHECKED;
            key->SendMessage(EM_SETPASSWORDCHAR,visible?0:L'●');
            key->Invalidate();
            return TRUE;
        }
        if (LOWORD(w)==IDC_TEST_CONNECTION && connection_ && !checking_) { EndDialog(IDC_TEST_CONNECTION); return TRUE; }
        return CDialog::OnCommand(w,l);
    }
    BOOL OnInitDialog() override {
        CDialog::OnInitDialog();
        for (const auto id:{IDC_WEBAPP_URL,IDC_SPREADSHEET_ID,IDC_PC_KEY,IDC_SHOW_PC_KEY,IDC_TEST_CONNECTION})
            GetDlgItem(id)->EnableWindow(connection_!=nullptr);
        if (connection_) {
            SetDlgItemText(IDC_WEBAPP_URL,connection_->url);
            SetDlgItemText(IDC_SPREADSHEET_ID,connection_->spreadsheetId);
            GetDlgItem(IDC_PC_KEY)->SendMessage(EM_SETPASSWORDCHAR,L'●');
            SetDlgItemText(IDC_PC_KEY,connection_->key);
        }
        SetDlgItemText(IDC_JOB_ID,userOf(job_));
        SetDlgItemText(IDC_GOOGLE_ID,userOf(google_));
        SetDlgItemText(IDC_DESK_ID,userOf(desk_));
        for (const auto id:{IDC_JOB_ID,IDC_GOOGLE_ID,IDC_DESK_ID}) limit(*this,id,200);
        for (const auto id:{IDC_JOB_PASSWORD,IDC_GOOGLE_PASSWORD,IDC_DESK_PASSWORD,IDC_DESK_REPEAT}) limit(*this,id,256);
        return TRUE;
    }
    void OnCancel() override { if (!checking_) CDialog::OnCancel(); }
    void OnOK() override {
        if (checking_) return;
        if (!readable(job_) || !readable(google_) || !readable(desk_)) {
            AfxMessageBox(L"Windows 자격 증명 관리자에 접근하지 못했습니다.");
            return;
        }
        CString jobUser,googleUser,deskUser;
        Password jobPassword,googlePassword,deskPassword,repeat;
        GetDlgItemText(IDC_JOB_ID,jobUser); jobUser.Trim();
        GetDlgItemText(IDC_GOOGLE_ID,googleUser); googleUser.Trim();
        GetDlgItemText(IDC_DESK_ID,deskUser); deskUser.Trim();
        GetDlgItemText(IDC_JOB_PASSWORD,jobPassword.text);
        GetDlgItemText(IDC_GOOGLE_PASSWORD,googlePassword.text);
        GetDlgItemText(IDC_DESK_PASSWORD,deskPassword.text);
        GetDlgItemText(IDC_DESK_REPEAT,repeat.text);
        if (deskUser.IsEmpty() || (!desk_.record && deskPassword.text.IsEmpty())) {
            AfxMessageBox(L"프로그램 실행용 아이디와 비밀번호를 입력하세요.");
            return;
        }
        if (deskPassword.text!=repeat.text) { AfxMessageBox(L"프로그램 비밀번호 확인이 다릅니다."); return; }
        if ((!jobPassword.text.IsEmpty() && jobUser.IsEmpty()) ||
            (!googlePassword.text.IsEmpty() && googleUser.IsEmpty()) ||
            (!jobUser.IsEmpty() && jobUser!=userOf(job_) && jobPassword.text.IsEmpty()) ||
            (!googleUser.IsEmpty() && googleUser!=userOf(google_) && googlePassword.text.IsEmpty()) ||
            (jobUser.IsEmpty() && job_.record) || (googleUser.IsEmpty() && google_.record)) {
            AfxMessageBox(L"잡스타와 Google 계정을 저장할 때 아이디와 비밀번호를 확인하세요.");
            return;
        }
        Verifier verifier;
        const bool newPassword=!deskPassword.text.IsEmpty();
        if (newPassword &&
            (BCryptGenRandom(nullptr,verifier.salt.data(),static_cast<ULONG>(verifier.salt.size()),BCRYPT_USE_SYSTEM_PREFERRED_RNG)<0 ||
             !derive(deskPassword.text,verifier,verifier.hash))) {
            AfxMessageBox(L"프로그램 비밀번호 검증 정보를 만들지 못했습니다.");
            return;
        }
        bool deskSaved=true;
        if (newPassword) deskSaved=write(kDesk,deskUser,&verifier,sizeof(verifier));
        else if (deskUser!=userOf(desk_))
            deskSaved=write(kDesk,deskUser,desk_.record->CredentialBlob,desk_.record->CredentialBlobSize);
        SecureZeroMemory(&verifier,sizeof(verifier));
        if (!deskSaved) { AfxMessageBox(L"프로그램 실행 계정을 저장하지 못했습니다."); return; }
        const bool jobSaved=saveSite(kJob,job_,jobUser,jobPassword);
        const bool googleSaved=saveSite(kGoogle,google_,googleUser,googlePassword);
        if (!jobSaved || !googleSaved) {
            job_=read(kJob); google_=read(kGoogle); desk_=read(kDesk);
            AfxMessageBox(!jobSaved && !googleSaved ? L"잡스타와 Google 계정을 저장하지 못했습니다."
                : !jobSaved ? L"잡스타 계정을 저장하지 못했습니다." : L"Google 계정을 저장하지 못했습니다.");
            return;
        }
        for (auto id:{IDC_JOB_PASSWORD,IDC_GOOGLE_PASSWORD,IDC_DESK_PASSWORD,IDC_DESK_REPEAT}) SetDlgItemText(id,L"");
        if (connection_) {
            DeskConnection selected;
            GetDlgItemText(IDC_WEBAPP_URL,selected.url);
            GetDlgItemText(IDC_SPREADSHEET_ID,selected.spreadsheetId);
            GetDlgItemText(IDC_PC_KEY,selected.key);
            checking_=true;
            for (auto id:{IDOK,IDCANCEL,IDC_TEST_CONNECTION,IDC_WEBAPP_URL,IDC_SPREADSHEET_ID,IDC_PC_KEY,IDC_SHOW_PC_KEY})
                GetDlgItem(id)->EnableWindow(FALSE);
            SetDlgItemText(IDC_CONNECTION_STATUS,L"웹앱과 Google 시트 연결을 확인하는 중입니다…");
            checkConnection_(std::move(selected),[this](CString error) {
                checking_=false;
                if (error.IsEmpty()) { CDialog::OnOK(); return; }
                job_=read(kJob); google_=read(kGoogle); desk_=read(kDesk);
                SetDlgItemText(IDC_CONNECTION_STATUS,error);
                for (auto id:{IDOK,IDCANCEL,IDC_TEST_CONNECTION,IDC_WEBAPP_URL,IDC_SPREADSHEET_ID,IDC_PC_KEY,IDC_SHOW_PC_KEY})
                    GetDlgItem(id)->EnableWindow(TRUE);
            });
            return;
        }
        CDialog::OnOK();
    }
};

class LoginDialog final : public CDialog {
    const CREDENTIALW& record_;
public:
    explicit LoginDialog(const CREDENTIALW& record):CDialog(IDD_DESK_LOGIN),record_(record) {}
    BOOL OnInitDialog() override {
        CDialog::OnInitDialog();
        SetDlgItemText(IDC_LOGIN_ID,record_.UserName);
        limit(*this,IDC_LOGIN_ID,200);
        limit(*this,IDC_LOGIN_PASSWORD,256);
        GetDlgItem(IDC_LOGIN_PASSWORD)->SetFocus();
        return FALSE;
    }
    void OnOK() override {
        CString user;
        Password password;
        GetDlgItemText(IDC_LOGIN_ID,user); user.Trim();
        GetDlgItemText(IDC_LOGIN_PASSWORD,password.text);
        SetDlgItemText(IDC_LOGIN_PASSWORD,L"");
        if (!verify(record_,user,password.text)) {
            AfxMessageBox(L"프로그램 아이디 또는 비밀번호를 확인하세요.");
            GetDlgItem(IDC_LOGIN_PASSWORD)->SetFocus();
            return;
        }
        CDialog::OnOK();
    }
};

CString hashProfile(const CString& source) {
    BCRYPT_ALG_HANDLE provider=nullptr;
    BCRYPT_HASH_HANDLE hash=nullptr;
    std::array<UCHAR,32> result{};
    DWORD objectLength=0, obtained=0;
    if (BCryptOpenAlgorithmProvider(&provider,BCRYPT_SHA256_ALGORITHM,nullptr,0)<0) return {};
    const auto closeProvider=[](BCRYPT_ALG_HANDLE h){BCryptCloseAlgorithmProvider(h,0);};
    const auto closeHash=[](BCRYPT_HASH_HANDLE h){BCryptDestroyHash(h);};
    std::unique_ptr<void,decltype(closeProvider)> algorithm(provider,closeProvider);
    if (BCryptGetProperty(provider,BCRYPT_OBJECT_LENGTH,reinterpret_cast<PUCHAR>(&objectLength),
                          sizeof(objectLength),&obtained,0)<0) return {};
    std::vector<UCHAR> object(objectLength);
    if (BCryptCreateHash(provider,&hash,object.data(),objectLength,nullptr,0,0)<0) return {};
    std::unique_ptr<void,decltype(closeHash)> owner(hash,closeHash);
    if (BCryptHashData(hash,reinterpret_cast<PUCHAR>(const_cast<LPWSTR>(source.GetString())),
                       static_cast<ULONG>(source.GetLength()*sizeof(wchar_t)),0)<0 ||
        BCryptFinishHash(hash,result.data(),static_cast<ULONG>(result.size()),0)<0) return {};
    CString profile=L"계정-";
    for (auto byte:result) { CString part; part.Format(L"%02x",static_cast<unsigned>(byte)); profile+=part; }
    return profile;
}
} // namespace

bool ReadDeskConnection(const CString& ini,DeskConnection& settings) {
    wchar_t url[2048]{}, origin[512]{}, draft[2048]{}, spreadsheet[256]{};
    if (!GetPrivateProfileStringW(L"Connection",L"Url",L"",url,_countof(url),ini)) return false;
    GetPrivateProfileStringW(L"Connection",L"Origin",L"",origin,_countof(origin),ini);
    GetPrivateProfileStringW(L"Connection",L"DraftUrl",L"",draft,_countof(draft),ini);
    GetPrivateProfileStringW(L"Connection",L"SpreadsheetId",L"",spreadsheet,_countof(spreadsheet),ini);
    settings={url,origin,L"",draft,spreadsheet};
    const auto credential=read(kConnection);
    if (credential.record && credential.record->UserName && settings.url==credential.record->UserName &&
        credential.record->CredentialBlobSize==64*sizeof(wchar_t)) {
        wchar_t key[65]{};
        memcpy(key,credential.record->CredentialBlob,64*sizeof(wchar_t));
        settings.key=key;
        SecureZeroMemory(key,sizeof(key));
    }
    return true;
}
bool SaveDeskConnection(const CString& ini,const DeskConnection& value) {
    const auto previous=read(kConnection);
    if (!readable(previous) || !write(kConnection,value.url,value.key.GetString(),
        static_cast<DWORD>(value.key.GetLength()*sizeof(wchar_t)))) return false;
    const CString url=L"Url="+value.url, origin=L"Origin="+value.origin;
    std::vector<wchar_t> section;
    section.insert(section.end(),url.GetString(),url.GetString()+url.GetLength()+1);
    section.insert(section.end(),origin.GetString(),origin.GetString()+origin.GetLength()+1);
    const CString draft=L"DraftUrl="+value.draftUrl;
    section.insert(section.end(),draft.GetString(),draft.GetString()+draft.GetLength()+1);
    const CString spreadsheet=L"SpreadsheetId="+value.spreadsheetId;
    section.insert(section.end(),spreadsheet.GetString(),spreadsheet.GetString()+spreadsheet.GetLength()+1);
    section.push_back(0);
    if (WritePrivateProfileSectionW(L"Connection",section.data(),ini)) return true;
    if (previous.record) write(kConnection,previous.record->UserName,
        previous.record->CredentialBlob,previous.record->CredentialBlobSize);
    else CredDeleteW(kConnection,CRED_TYPE_GENERIC,0);
    return false;
}
INT_PTR EditDeskAccounts(CWnd* parent,const DeskConnection* connection,std::function<void(DeskConnection,std::function<void(CString)>)> checkConnection) {
    AccountDialog dialog(parent,connection,std::move(checkConnection));
    return dialog.DoModal();
}
bool AuthenticateDesk() {
    auto saved=read(kDesk);
    if (saved.error==ERROR_NOT_FOUND) return EditDeskAccounts(nullptr)==IDOK;
    if (!saved.record) {
        AfxMessageBox(L"프로그램 실행 계정을 Windows 자격 증명 관리자에서 읽을 수 없습니다.");
        return false;
    }
    LoginDialog dialog(*saved.record);
    return dialog.DoModal()==IDOK;
}
CString DeskProfileName() {
    CString identity;
    for (const auto name:{kDesk,kJob,kGoogle}) {
        const auto saved=read(name);
        if (!readable(saved)) return {};
        const auto id=userOf(saved);
        CString part;
        part.Format(L"%d:",id.GetLength());
        identity+=part+id;
    }
    return hashProfile(identity);
}


CString DeskLoginId() {
    return userOf(read(kDesk));
}
