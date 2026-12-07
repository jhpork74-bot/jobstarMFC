#pragma once
#include <afxwin.h>
#include <functional>

struct DeskConnection { CString url, origin, key, draftUrl, spreadsheetId; };
bool SaveDeskConnection(const CString& ini,const DeskConnection& settings);
bool ReadDeskConnection(const CString& ini, DeskConnection& settings);

// Runs before any browser views are created.
bool AuthenticateDesk();
INT_PTR EditDeskAccounts(CWnd* parent, const DeskConnection* connection=nullptr,
                         std::function<void(DeskConnection,std::function<void(CString)>)> checkConnection={});
CString DeskProfileName();

CString DeskLoginId();
