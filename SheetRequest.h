#pragma once
#include <winhttp.h>
#include <chrono>
#include <string>
#include <utility>

struct SheetResponse {
    std::string json;
    std::wstring error;
};

inline SheetResponse PostSheetRequest(const std::wstring& endpoint, std::string body) {
    struct Handle {
        HINTERNET value;
        ~Handle() { if (value) WinHttpCloseHandle(value); }
    };
    constexpr wchar_t prefix[]=L"https://script.google.com";
    constexpr wchar_t redirect[]=L"https://script.googleusercontent.com/";
    if (endpoint.rfind(std::wstring(prefix)+L"/macros/s/",0)!=0)
        return {{},L"Apps Script 주소를 확인해 주세요."};
    const Handle session{WinHttpOpen(L"JobstarDesk/1.0",WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
        WINHTTP_NO_PROXY_NAME,WINHTTP_NO_PROXY_BYPASS,0)};
    const SheetResponse networkError{{},L"Google Apps Script HTTPS 연결에 실패했습니다."};
    if (!session.value || !WinHttpSetTimeouts(session.value,8000,8000,10000,20000)) return networkError;
    const auto deadline=std::chrono::steady_clock::now()+std::chrono::seconds(40);
    std::wstring path=endpoint.substr(_countof(prefix)-1);
    for (int hop=0;hop<2;++hop) {
        const Handle server{WinHttpConnect(session.value,hop==0?L"script.google.com":L"script.googleusercontent.com",
            INTERNET_DEFAULT_HTTPS_PORT,0)};
        if (!server.value) return networkError;
        const Handle request{WinHttpOpenRequest(server.value,hop==0?L"POST":L"GET",path.c_str(),
            nullptr,WINHTTP_NO_REFERER,WINHTTP_DEFAULT_ACCEPT_TYPES,WINHTTP_FLAG_SECURE)};
        if (!request.value) return networkError;
        DWORD disabled=WINHTTP_DISABLE_REDIRECTS;
        const DWORD length=hop==0?static_cast<DWORD>(body.size()):0;
        if (!WinHttpSetOption(request.value,WINHTTP_OPTION_DISABLE_FEATURE,&disabled,sizeof(disabled)) ||
            !WinHttpSendRequest(request.value,hop==0?L"Content-Type: application/json; charset=utf-8":WINHTTP_NO_ADDITIONAL_HEADERS,
                hop==0?static_cast<DWORD>(-1):0,hop==0?body.data():WINHTTP_NO_REQUEST_DATA,length,length,0) ||
            !WinHttpReceiveResponse(request.value,nullptr)) return networkError;
        DWORD status=0, size=sizeof(status);
        if (!WinHttpQueryHeaders(request.value,WINHTTP_QUERY_STATUS_CODE|WINHTTP_QUERY_FLAG_NUMBER,
            WINHTTP_HEADER_NAME_BY_INDEX,&status,&size,WINHTTP_NO_HEADER_INDEX)) return networkError;
        if (status==302 || status==303) {
            wchar_t location[8192]{};
            size=sizeof(location);
            if (hop!=0 || !WinHttpQueryHeaders(request.value,WINHTTP_QUERY_LOCATION,WINHTTP_HEADER_NAME_BY_INDEX,
                location,&size,WINHTTP_NO_HEADER_INDEX)) return networkError;
            const std::wstring url=location;
            if (url.rfind(redirect,0)!=0)
                return {{},L"Apps Script 배포의 PC 접근 권한을 확인해 주세요. Google 로그인 화면으로 이동했습니다."};
            path=url.substr(_countof(redirect)-2);
            continue;
        }
        if (status!=200) return {{},L"Apps Script HTTP "+std::to_wstring(status)+
            L" · 배포 주소와 PC 접근 권한을 확인해 주세요."};
        std::string response;
        char buffer[8192];
        for (;;) {
            DWORD lengthRead=0;
            if (std::chrono::steady_clock::now()>=deadline ||
                !WinHttpReadData(request.value,buffer,sizeof(buffer),&lengthRead)) return networkError;
            if (!lengthRead) break;
            if (response.size()+lengthRead>2*1024*1024)
                return {{},L"Google 시트 응답이 너무 큽니다."};
            response.append(buffer,lengthRead);
        }
        const auto first=response.find_first_not_of(" \r\n\t");
        if (first==std::string::npos || response[first]!='{')
            return {{},L"Apps Script가 JSON을 반환하지 않았습니다. PC_연결.gs와 웹앱 배포를 확인해 주세요."};
        return {std::move(response),{}};
    }
    return networkError;
}
