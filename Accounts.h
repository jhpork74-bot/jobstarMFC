#pragma once
#include <afxwin.h>
struct DeskConnection { CString url, origin, draftUrl, spreadsheetId, connectionKey; };
bool SaveDeskConnection(const CString& ini,const DeskConnection& settings);
bool ReadDeskConnection(const CString& ini,DeskConnection& settings);
CString DeskProfileName(const CString& ini);
