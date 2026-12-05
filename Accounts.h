#pragma once
#include <afxwin.h>

// Runs before any browser views are created.
bool AuthenticateDesk();
bool EditDeskAccounts(CWnd* parent);
CString DeskProfileName();
