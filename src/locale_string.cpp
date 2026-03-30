#include "locale_string.h"

namespace OutlookIMPlugin {

CLocaleString::CLocaleString(const std::wstring& value, LCID localeId)
    : value_(value), localeId_(localeId) {}

HRESULT STDMETHODCALLTYPE CLocaleString::QueryInterface(REFIID riid, void** ppvObject) {
    if (!ppvObject) {
        return E_INVALIDARG;
    }

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == UCCollaborationLib::IID_ILocaleString) {
        *ppvObject = static_cast<UCCollaborationLib::ILocaleString*>(this);
        AddRef();
        return S_OK;
    }

    *ppvObject = nullptr;
    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE CLocaleString::AddRef() {
    return ++refCount_;
}

ULONG STDMETHODCALLTYPE CLocaleString::Release() {
    ULONG count = --refCount_;
    if (count == 0) {
        delete this;
    }
    return count;
}

HRESULT STDMETHODCALLTYPE CLocaleString::get_Value(BSTR* value) {
    if (!value) {
        return E_INVALIDARG;
    }
#ifdef _WIN32
    *value = ::SysAllocString(value_.c_str());
    if (!*value && !value_.empty()) {
        return E_OUTOFMEMORY;
    }
#else
    // Non-Windows stub: allocate a copy of the wide string.
    // In test builds, BSTR is just wchar_t*, so we allocate with new[].
    size_t len = value_.size();
    wchar_t* buf = new (std::nothrow) wchar_t[len + 1];
    if (!buf && len > 0) {
        return E_OUTOFMEMORY;
    }
    if (buf) {
        std::copy(value_.begin(), value_.end(), buf);
        buf[len] = L'\0';
    }
    *value = buf;
#endif
    return S_OK;
}

HRESULT STDMETHODCALLTYPE CLocaleString::get_LocaleId(LCID* localeId) {
    if (!localeId) {
        return E_INVALIDARG;
    }
    *localeId = localeId_;
    return S_OK;
}

} // namespace OutlookIMPlugin
