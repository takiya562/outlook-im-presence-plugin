// CContact implementation — IContact2 COM class.
// Validates: Requirements 4.1, 4.2, 4.3, 4.4

#include "contact.h"

#include <cstring>
#include <new>

namespace OutlookIMPlugin {

// ── Construction / Destruction ────────────────────────────────────────────

CContact::CContact(const std::wstring& sipUri)
    : m_sipUri(sipUri)
{
    // Default PresenceData already has availability=Offline, activity=Offline
}

CContact::~CContact() = default;

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContact::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(static_cast<UCCollaborationLib::IContact2*>(this));
    } else if (riid == UCCollaborationLib::IID_IContact) {
        *ppvObject = static_cast<UCCollaborationLib::IContact*>(this);
    } else if (riid == UCCollaborationLib::IID_IContact2) {
        *ppvObject = static_cast<UCCollaborationLib::IContact2*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CContact")
}

ULONG STDMETHODCALLTYPE CContact::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CContact::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IContact ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContact::GetContactInformation(
    UCCollaborationLib::ContactInformationType type,
    VARIANT* value)
{
    COM_TRY_BEGIN

    if (!value) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);

    // Zero-initialise the VARIANT
    std::memset(value, 0, sizeof(VARIANT));

    using CIT = UCCollaborationLib::ContactInformationType;

    switch (type) {
    case CIT::Availability:
        value->vt   = VT_I4;
        value->lVal = static_cast<long>(static_cast<int>(m_presence.availability));
        return S_OK;

    case CIT::Activity:
        value->vt   = VT_I4;
        value->lVal = static_cast<long>(static_cast<int>(m_presence.activity));
        return S_OK;

    case CIT::DisplayName:
        value->vt      = VT_BSTR;
        value->bstrVal = AllocBSTR(m_presence.displayName);
        return S_OK;

    case CIT::StatusText:
        value->vt      = VT_BSTR;
        value->bstrVal = AllocBSTR(m_presence.statusText);
        return S_OK;

    case CIT::PhotoUrl:
        value->vt      = VT_BSTR;
        value->bstrVal = AllocBSTR(m_presence.photoUrl);
        return S_OK;

    default:
        return E_NOTIMPL;
    }

    COM_TRY_END(L"CContact")
}

HRESULT STDMETHODCALLTYPE CContact::get_Uri(BSTR* uri) {
    COM_TRY_BEGIN

    if (!uri) {
        return E_INVALIDARG;
    }
    *uri = AllocBSTR(m_sipUri);
    return S_OK;

    COM_TRY_END(L"CContact")
}

// ── IContact2 ─────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContact::GetContactInformationEx(
    UCCollaborationLib::ContactInformationType type,
    VARIANT* value)
{
    // Delegates to GetContactInformation
    return GetContactInformation(type, value);
}

// ── Presence cache management ─────────────────────────────────────────────

void CContact::UpdatePresence(const PresenceData& data) {
    std::lock_guard<std::mutex> lock(m_mutex);
    m_presence = data;
}

PresenceData CContact::GetPresenceData() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    return m_presence;
}

// ── Event sink mechanism ──────────────────────────────────────────────────

void CContact::AddSink(UCCollaborationLib::_IContactEvents* sink) {
    if (!sink) return;
    std::lock_guard<std::mutex> lock(m_sinkMutex);
    m_sinks.push_back(sink);
}

void CContact::RemoveSink(UCCollaborationLib::_IContactEvents* sink) {
    if (!sink) return;
    std::lock_guard<std::mutex> lock(m_sinkMutex);
    m_sinks.erase(
        std::remove(m_sinks.begin(), m_sinks.end(), sink),
        m_sinks.end());
}

void CContact::NotifyContactInformationChanged(
    UCCollaborationLib::ContactInformationType* changedTypes,
    int typeCount)
{
    // Take a snapshot of sinks under lock, then fire outside lock
    std::vector<UCCollaborationLib::_IContactEvents*> snapshot;
    {
        std::lock_guard<std::mutex> lock(m_sinkMutex);
        snapshot = m_sinks;
    }
    for (auto* sink : snapshot) {
        if (sink) {
            sink->OnContactInformationChanged(this, changedTypes, typeCount);
        }
    }
}

// ── BSTR helpers ──────────────────────────────────────────────────────────

BSTR CContact::AllocBSTR(const std::wstring& str) {
#ifdef _WIN32
    return ::SysAllocString(str.c_str());
#else
    // Non-Windows stub: allocate a wchar_t buffer (tests only)
    if (str.empty()) {
        wchar_t* bstr = new (std::nothrow) wchar_t[1];
        if (bstr) bstr[0] = L'\0';
        return bstr;
    }
    size_t len = str.size();
    wchar_t* bstr = new (std::nothrow) wchar_t[len + 1];
    if (bstr) {
        std::memcpy(bstr, str.c_str(), len * sizeof(wchar_t));
        bstr[len] = L'\0';
    }
    return bstr;
#endif
}

void CContact::FreeBSTR(BSTR bstr) {
#ifdef _WIN32
    ::SysFreeString(bstr);
#else
    delete[] bstr;
#endif
}

} // namespace OutlookIMPlugin
