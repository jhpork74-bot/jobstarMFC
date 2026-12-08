#include "Accounts.h"
#include <bcrypt.h>
#include <wincred.h>
#include <array>
#include <cstring>
#include <memory>
#include <vector>

namespace {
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
    settings.url=url;
    settings.origin=origin;
    settings.draftUrl=draft;
    settings.spreadsheetId=spreadsheet;
    settings.connectionKey.Empty();
    PCREDENTIALW record=nullptr;
    if (CredReadW(L"JobstarDesk/PCConnection",CRED_TYPE_GENERIC,0,&record)) {
        if (record->UserName && settings.url==record->UserName &&
            record->CredentialBlobSize==64*sizeof(wchar_t)) {
            wchar_t key[65]{};
            memcpy(key,record->CredentialBlob,record->CredentialBlobSize);
            settings.connectionKey=key;
            SecureZeroMemory(key,sizeof(key));
        }
        if (record->CredentialBlob && record->CredentialBlobSize)
            SecureZeroMemory(record->CredentialBlob,record->CredentialBlobSize);
        CredFree(record);
    }
    return true;
}
bool SaveDeskConnection(const CString& ini,const DeskConnection& value) {
    const CString url=L"Url="+value.url, origin=L"Origin="+value.origin;
    std::vector<wchar_t> section;
    section.insert(section.end(),url.GetString(),url.GetString()+url.GetLength()+1);
    section.insert(section.end(),origin.GetString(),origin.GetString()+origin.GetLength()+1);
    const CString draft=L"DraftUrl="+value.draftUrl;
    section.insert(section.end(),draft.GetString(),draft.GetString()+draft.GetLength()+1);
    const CString spreadsheet=L"SpreadsheetId="+value.spreadsheetId;
    section.insert(section.end(),spreadsheet.GetString(),spreadsheet.GetString()+spreadsheet.GetLength()+1);
    section.push_back(0);
    constexpr wchar_t target[]=L"JobstarDesk/PCConnection";
    PCREDENTIALW previous=nullptr;
    if (!CredReadW(target,CRED_TYPE_GENERIC,0,&previous) && GetLastError()!=ERROR_NOT_FOUND) return false;
    const auto release=[](CREDENTIALW* record) { if (record) {
        if (record->CredentialBlob && record->CredentialBlobSize)
            SecureZeroMemory(record->CredentialBlob,record->CredentialBlobSize);
        CredFree(record);
    } };
    std::unique_ptr<CREDENTIALW,decltype(release)> previousKey(previous,release);
    CREDENTIALW credential{};
    credential.Type=CRED_TYPE_GENERIC;
    credential.TargetName=const_cast<LPWSTR>(target);
    credential.UserName=const_cast<LPWSTR>(value.url.GetString());
    credential.CredentialBlob=reinterpret_cast<LPBYTE>(const_cast<LPWSTR>(value.connectionKey.GetString()));
    credential.CredentialBlobSize=static_cast<DWORD>(value.connectionKey.GetLength()*sizeof(wchar_t));
    credential.Persist=CRED_PERSIST_LOCAL_MACHINE;
    if (!CredWriteW(&credential,0)) return false;
    if (WritePrivateProfileSectionW(L"Connection",section.data(),ini)) return true;
    if (previousKey) CredWriteW(previousKey.get(),0);
    else CredDeleteW(target,CRED_TYPE_GENERIC,0);
    return false;
}

// Commit the legacy profile alias before removing any stored account entries.
CString DeskProfileName(const CString& ini) {
    const wchar_t* targets[]={L"JobstarDesk/Startup",L"JobstarDesk/Jobstar",L"JobstarDesk/Google"};
    wchar_t stored[100]{};
    GetPrivateProfileStringW(L"Browser",L"ProfileAlias",L"",stored,_countof(stored),ini);
    CString profile(stored);
    const CString prefix=L"계정-";
    const CString digest=profile.Mid(prefix.GetLength());
    if (profile.Left(prefix.GetLength())!=prefix || digest.GetLength()!=64 ||
        digest.SpanIncluding(L"0123456789abcdef")!=digest) {
        CString identity;
        for (const auto target:targets) {
            PCREDENTIALW credential=nullptr;
            if (!CredReadW(target,CRED_TYPE_GENERIC,0,&credential) && GetLastError()!=ERROR_NOT_FOUND) return {};
            CString id;
            if (credential) {
                if (credential->UserName) id=credential->UserName;
                if (credential->CredentialBlob && credential->CredentialBlobSize)
                    SecureZeroMemory(credential->CredentialBlob,credential->CredentialBlobSize);
                CredFree(credential);
            }
            CString part;
            part.Format(L"%d:",id.GetLength());
            identity+=part+id;
        }
        profile=hashProfile(identity);
        if (profile.IsEmpty() || !WritePrivateProfileStringW(L"Browser",L"ProfileAlias",profile,ini)) return {};
    }
    for (const auto target:targets)
        if (!CredDeleteW(target,CRED_TYPE_GENERIC,0) && GetLastError()!=ERROR_NOT_FOUND) return {};
    return profile;
}
