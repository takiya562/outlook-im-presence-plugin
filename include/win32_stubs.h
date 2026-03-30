#pragma once
// Minimal Win32 type stubs for non-Windows builds (testing/CI only).
// On Windows, the real headers are used instead.

// E_BOUNDS is not defined in older MinGW headers — provide a fallback.
#ifdef _WIN32
#include <windows.h>
#ifndef E_BOUNDS
#define E_BOUNDS ((HRESULT)0x8000000BL)
#endif
#endif

#ifndef _WIN32

#include <cstdint>
#include <cstring>

// Basic Windows types
typedef long HRESULT;
typedef unsigned long DWORD;
typedef unsigned long LCID;
typedef wchar_t* BSTR;
typedef wchar_t* LPWSTR;
typedef const wchar_t* LPCWSTR;
typedef void* SAFEARRAY;
typedef unsigned long ULONG;
typedef int BOOL;

#define STDMETHODCALLTYPE
#define __declspec(x)

// HRESULT values
#define S_OK            ((HRESULT)0L)
#define S_FALSE         ((HRESULT)1L)
#define E_FAIL          ((HRESULT)0x80004005L)
#define E_INVALIDARG    ((HRESULT)0x80070057L)
#define E_OUTOFMEMORY   ((HRESULT)0x8007000EL)
#define E_NOINTERFACE   ((HRESULT)0x80004002L)
#define E_UNEXPECTED    ((HRESULT)0x8000FFFFL)
#define E_NOTIMPL       ((HRESULT)0x80004001L)
#define E_BOUNDS        ((HRESULT)0x8000000BL)
#define CLASS_E_NOAGGREGATION ((HRESULT)0x80040110L)
#define SUCCEEDED(hr)   (((HRESULT)(hr)) >= 0)
#define FAILED(hr)      (((HRESULT)(hr)) < 0)

// GUID
struct GUID {
    uint32_t Data1;
    uint16_t Data2;
    uint16_t Data3;
    uint8_t  Data4[8];
};
typedef GUID IID;
typedef GUID CLSID;
#define REFIID const IID&

inline bool operator==(const GUID& a, const GUID& b) {
    return memcmp(&a, &b, sizeof(GUID)) == 0;
}

// VARIANT (simplified)
struct VARIANT {
    unsigned short vt;
    union {
        long lVal;
        BSTR bstrVal;
        int intVal;
    };
};

#define VT_EMPTY 0
#define VT_I4    3
#define VT_BSTR  8

// FILETIME
struct FILETIME {
    DWORD dwLowDateTime;
    DWORD dwHighDateTime;
};

// IUnknown
struct IUnknown {
    virtual HRESULT QueryInterface(REFIID riid, void** ppvObject) = 0;
    virtual ULONG AddRef() = 0;
    virtual ULONG Release() = 0;
    virtual ~IUnknown() = default;
};

static const GUID IID_IUnknown =
    {0x00000000, 0x0000, 0x0000, {0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46}};

#endif // !_WIN32
