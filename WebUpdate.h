#pragma once

// Included inside the same namespace as the application's JSON and UTF-8 helpers.
struct UpdateHttpHandle {
    HINTERNET value;
    ~UpdateHttpHandle() { if (value) WinHttpCloseHandle(value); }
};

std::string updateUtf8(const CString& value) {
    const int size=WideCharToMultiByte(CP_UTF8,0,value.GetString(),value.GetLength(),nullptr,0,nullptr,nullptr);
    std::string result(size,'\0');
    if (size) WideCharToMultiByte(CP_UTF8,0,value.GetString(),value.GetLength(),result.data(),size,nullptr,nullptr);
    return result;
}
CString formValue(const CString& value) {
    CString output;
    for (unsigned char c:updateUtf8(value)) {
        if ((c>='A'&&c<='Z')||(c>='a'&&c<='z')||(c>='0'&&c<='9')||c=='-'||c=='_'||c=='.') output.AppendChar(c);
        else { CString encoded; encoded.Format(L"%%%02X",static_cast<unsigned>(c)); output+=encoded; }
    }
    return output;
}
JsonObject updateRequest(const wchar_t* host,const wchar_t* verb,const CString& path,
                         const CString& headers,const CString& payload=L"") {
    const UpdateHttpHandle session{WinHttpOpen(L"JobstarDesk",WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,nullptr,nullptr,0)};
    if (!session.value) throw CString(L"HTTPS 초기화 실패");
    WinHttpSetTimeouts(session.value,8000,8000,15000,30000);
    const UpdateHttpHandle server{WinHttpConnect(session.value,host,443,0)};
    if (!server.value) throw CString(L"Google 서버 연결 실패");
    const UpdateHttpHandle request{WinHttpOpenRequest(server.value,verb,path,nullptr,nullptr,nullptr,WINHTTP_FLAG_SECURE)};
    DWORD redirects=WINHTTP_DISABLE_REDIRECTS;
    auto body=updateUtf8(payload);
    const auto length=static_cast<DWORD>(body.size());
    if (!request.value || !WinHttpSetOption(request.value,WINHTTP_OPTION_DISABLE_FEATURE,&redirects,sizeof redirects) ||
        !WinHttpSendRequest(request.value,headers,static_cast<DWORD>(-1),length?body.data():nullptr,length,length,0) ||
        !WinHttpReceiveResponse(request.value,nullptr)) throw CString(L"Google API 요청 실패");
    DWORD status=0,size=sizeof status;
    if (!WinHttpQueryHeaders(request.value,WINHTTP_QUERY_STATUS_CODE|WINHTTP_QUERY_FLAG_NUMBER,nullptr,&status,&size,nullptr))
        throw CString(L"Google API 응답 확인 실패");
    if (status<200 || status>=300) {
        CString error; error.Format(L"%s %s · HTTP %lu. API 설정과 관리자 권한을 확인하세요.",verb,path.GetString(),status);
        throw error;
    }
    std::string response;
    char chunk[8192];
    DWORD count=0;
    do {
        if (!WinHttpReadData(request.value,chunk,sizeof chunk,&count) || response.size()+count>32*1024*1024)
            throw CString(L"Google API 응답 읽기 실패");
        response.append(chunk,count);
    } while (count);
    return JsonObject::Parse(winrt::to_hstring(response));
}

void writeUpdateBackup(const std::filesystem::path& path,const winrt::hstring& source) {
    const auto bytes=winrt::to_string(source);
    std::ofstream file(path,std::ios::binary);
    file.write(bytes.data(),static_cast<std::streamsize>(bytes.size()));
    file.close();
    std::ifstream restored(path,std::ios::binary);
    if (!file || !restored || std::string(std::istreambuf_iterator<char>(restored),{})!=bytes)
        throw CString(L"복구 파일 쓰기 또는 검증 실패");
}

void applyWebUpdate(const CString& project,const CString& deployment,const CString& token,
                    const CString& source,const std::filesystem::path& backup) {
    const CString base=L"/v1/projects/"+project;
    const CString target=base+L"/deployments/"+deployment;
    const CString headers=L"Authorization: Bearer "+token+L"\r\nContent-Type: application/json";
    auto api=[&](const wchar_t* verb,const CString& path,const CString& payload=L"") {
        return updateRequest(L"script.googleapis.com",verb,path,headers,payload);
    };
    auto config=[&]() {
        const auto reply=api(L"GET",target);
        if (from(reply.GetNamedString(L"deploymentId"))!=deployment) throw CString(L"배포 ID 불일치");
        for (auto entry:reply.GetNamedArray(L"entryPoints")) {
            if (entry.GetObject().GetNamedString(L"entryPointType")==L"WEB_APP") return reply.GetNamedObject(L"deploymentConfig");
        }
        throw CString(L"웹앱 배포를 찾을 수 없습니다.");
    };
    auto content=[&](int version=0) {
        CString path=base+L"/content";
        if (version) { CString query; query.Format(L"?versionNumber=%d",version); path+=query; }
        JsonObject result;
        for (auto item:api(L"GET",path).GetNamedArray(L"files")) {
            const auto file=item.GetObject();
            const auto name=file.GetNamedString(L"name");
            JsonObject clean;
            for (const auto field:{L"name",L"type",L"source"}) clean.SetNamedValue(field,file.GetNamedValue(field));
            if (result.HasKey(name)) throw CString(L"중복된 Apps Script 파일 이름");
            result.Insert(name,clean);
        }
        return result;
    };
    auto same=[](const JsonObject& a,const JsonObject& b) {
        if (a.Size()!=b.Size()) return false;
        for (auto item:a)
            if (!b.HasKey(item.Key()) || b.Lookup(item.Key()).Stringify()!=item.Value().Stringify()) return false;
        return true;
    };
    const auto old=config();
    const int oldVersion=static_cast<int>(old.GetNamedNumber(L"versionNumber"));
    if (oldVersion<1 || from(old.GetNamedString(L"scriptId"))!=project) throw CString(L"기존 버전 배포를 확인하세요.");
    const auto files=content();
    auto deployed=content(oldVersion);
    for (const auto name:{L"AUTO",L"Index",L"appsscript"})
        if (!files.HasKey(name)) throw CString(L"기존 AUTO.gs, Index.html, appsscript.json을 확인하세요.");
    std::filesystem::create_directories(backup);
    writeUpdateBackup(backup/L"AUTO.gs",files.GetNamedObject(L"AUTO").GetNamedString(L"source"));
    writeUpdateBackup(backup/L"Index.html",files.GetNamedObject(L"Index").GetNamedString(L"source"));
    writeUpdateBackup(backup/L"appsscript.json",files.GetNamedObject(L"appsscript").GetNamedString(L"source"));
    writeUpdateBackup(backup/L"project.json",files.Stringify());
    writeUpdateBackup(backup/L"deployment.json",old.Stringify());
    auto desired=JsonObject::Parse(files.Stringify());
    auto currentOther=JsonObject::Parse(files.Stringify());
    currentOther.Remove(L"AUTO");
    deployed.Remove(L"AUTO");
    if (!same(currentOther,deployed)) throw CString(L"다른 파일에 미배포 수정이 있습니다. 복구 폴더를 확인하세요.");
    auto updatedAuto=desired.GetNamedObject(L"AUTO");
    put(updatedAuto,L"source",source);
    desired.Insert(L"AUTO",updatedAuto);
    if (!same(files,desired)) {
        if (!same(content(),files) || !same(config(),old)) throw CString(L"백업 중 원격 파일이 변경되었습니다.");
        JsonArray list;
        for (auto file:desired) list.Append(file.Value());
        JsonObject payload;
        payload.Insert(L"files",list);
        api(L"PUT",base+L"/content",from(payload.Stringify()));
    }
    if (!same(content(),desired)) throw CString(L"편집본 검증 실패");
    if (!same(content(oldVersion),desired)) {
        JsonObject description;
        put(description,L"description",kBuildId);
        const auto version=api(L"POST",base+L"/versions",from(description.Stringify())).GetNamedNumber(L"versionNumber");
        if (!same(content(static_cast<int>(version)),desired) || !same(config(),old))
            throw CString(L"새 버전 검증 실패");
        auto next=JsonObject::Parse(old.Stringify());
        next.Insert(L"versionNumber",JsonValue::CreateNumberValue(version));
        JsonObject payload;
        payload.Insert(L"deploymentConfig",next);
        api(L"PUT",target,from(payload.Stringify()));
    }
    if (!same(content(static_cast<int>(config().GetNamedNumber(L"versionNumber"))),desired))
        throw CString(L"배포 버전 확인 실패");
}

CString authorizeWebUpdate(const JsonObject& client) {
    WSADATA data{};
    if (WSAStartup(MAKEWORD(2,2),&data)) throw CString(L"OAuth 로컬 연결 초기화 실패");
    struct Winsock { ~Winsock() { WSACleanup(); } } winsock;
    struct Socket { SOCKET id; ~Socket() { if (id!=INVALID_SOCKET) closesocket(id); } };
    const Socket listener{socket(AF_INET,SOCK_STREAM,IPPROTO_TCP)};
    sockaddr_in address{};
    address.sin_family=AF_INET;
    address.sin_addr.s_addr=htonl(INADDR_LOOPBACK);
    int size=sizeof address;
    if (listener.id==INVALID_SOCKET ||
        bind(listener.id,reinterpret_cast<sockaddr*>(&address),size)!=0 ||
        getsockname(listener.id,reinterpret_cast<sockaddr*>(&address),&size)!=0 ||
        listen(listener.id,4)!=0) throw CString(L"OAuth 로컬 포트를 열 수 없습니다.");
    CString redirect; redirect.Format(L"http://127.0.0.1:%u/",static_cast<unsigned>(ntohs(address.sin_port)));
    const CString id=from(client.GetNamedString(L"client_id"));
    const CString secret=from(client.GetNamedString(L"client_secret"));
    const CString state=newToken()+newToken();
    const CString verifier=newToken()+newToken();
    auto bytes=updateUtf8(verifier);
    BYTE digest[32]{};
    BCRYPT_ALG_HANDLE algorithm{};
    if (BCryptOpenAlgorithmProvider(&algorithm,BCRYPT_SHA256_ALGORITHM,nullptr,0)<0)
        throw CString(L"OAuth SHA-256 초기화 실패");
    const auto hashStatus=BCryptHash(algorithm,nullptr,0,reinterpret_cast<PUCHAR>(bytes.data()),
        static_cast<ULONG>(bytes.size()),digest,sizeof digest);
    BCryptCloseAlgorithmProvider(algorithm,0);
    wchar_t encoded[64]{};
    DWORD encodedLength=_countof(encoded);
    if (hashStatus<0 || !CryptBinaryToStringW(digest,sizeof digest,CRYPT_STRING_BASE64|CRYPT_STRING_NOCRLF,encoded,&encodedLength))
        throw CString(L"OAuth 검증 코드 생성 실패");
    CString challenge=encoded;
    challenge.Replace(L'+',L'-');
    challenge.Replace(L'/',L'_');
    challenge.TrimRight(L'=');
    const CString url=L"https://accounts.google.com/o/oauth2/v2/auth?response_type=code&client_id="+formValue(id)
        +L"&redirect_uri="+formValue(redirect)+L"&state="+formValue(state)
        +L"&code_challenge_method=S256&code_challenge="+challenge
        +L"&scope=https%3A%2F%2Fwww.googleapis.com%2Fauth%2Fscript.projects%20https%3A%2F%2Fwww.googleapis.com%2Fauth%2Fscript.deployments";
    if (reinterpret_cast<INT_PTR>(ShellExecuteW(nullptr,L"open",url,nullptr,nullptr,SW_SHOWNORMAL))<=32)
        throw CString(L"Google 승인 브라우저를 열 수 없습니다.");
    const auto deadline=std::chrono::steady_clock::now()+std::chrono::minutes(4);
    const auto expectedState=updateUtf8(formValue(state));
    while (std::chrono::steady_clock::now()<deadline) {
        fd_set pending; FD_ZERO(&pending); FD_SET(listener.id,&pending);
        timeval timeout{1,0};
        if (select(0,&pending,nullptr,nullptr,&timeout)!=1) continue;
        const Socket peer{accept(listener.id,nullptr,nullptr)};
        if (peer.id==INVALID_SOCKET) continue;
        DWORD readTimeout=2000;
        setsockopt(peer.id,SOL_SOCKET,SO_RCVTIMEO,reinterpret_cast<const char*>(&readTimeout),sizeof readTimeout);
        std::string line;
        char buffer[1024];
        while (line.size()<8192 && line.find("\r\n")==std::string::npos) {
            const int count=recv(peer.id,buffer,sizeof buffer,0);
            if (count<=0) break;
            line.append(buffer,count);
        }
        std::smatch match;
        if (!std::regex_search(line,match,std::regex(R"(^GET /\?([^ ]+) HTTP/1\.[01]\r\n)"))) continue;
        const std::string query="&"+match[1].str()+"&";
        if (query.find("&state="+expectedState+"&")==std::string::npos) continue;
        const auto codeStart=query.find("&code=");
        constexpr char reply[]="HTTP/1.1 200 OK\r\nContent-Type: text/plain\r\nConnection: close\r\n\r\nReturn to JobstarDesk.";
        send(peer.id,reply,sizeof reply-1,0);
        if (codeStart==std::string::npos) throw CString(L"Google 승인이 취소되거나 거부되었습니다.");
        const auto code=query.substr(codeStart+6,query.find('&',codeStart+6)-codeStart-6);
        if (!std::regex_match(code,std::regex("[A-Za-z0-9_%./~-]+"))) throw CString(L"Google 승인 응답 오류");
        const CString body=L"grant_type=authorization_code&client_id="+formValue(id)+L"&client_secret="+formValue(secret)
            +L"&redirect_uri="+formValue(redirect)+L"&code_verifier="+formValue(verifier)+L"&code="+from(winrt::to_hstring(code));
        const CString token=from(updateRequest(L"oauth2.googleapis.com",L"POST",L"/token",
            L"Content-Type: application/x-www-form-urlencoded",body).GetNamedString(L"access_token"));
        if (token.IsEmpty() || token.FindOneOf(L"\r\n")>=0) throw CString(L"Google 액세스 토큰 오류");
        return token;
    }
    throw CString(L"Google 승인 시간이 초과되었습니다.");
}
