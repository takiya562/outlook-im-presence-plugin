// CLyncClient and CSelf implementation.
// Validates: Requirements 3.1, 3.2, 3.3, 3.4, 3.5, 6.2, 6.3

#include "lync_client.h"

#include <cstring>
#include <new>

namespace OutlookIMPlugin {

// ═══════════════════════════════════════════════════════════════════════════
// CSelf
// ═══════════════════════════════════════════════════════════════════════════

CSelf::CSelf(const std::wstring& sipUri)
    : m_sipUri(sipUri)
{
}

CSelf::~CSelf() = default;

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CSelf::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::ISelf*>(this));
    } else if (riid == UCCollaborationLib::IID_ISelf) {
        *ppvObject = static_cast<UCCollaborationLib::ISelf*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CSelf")
}

ULONG STDMETHODCALLTYPE CSelf::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CSelf::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── ISelf ─────────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CSelf::get_Uri(BSTR* uri) {
    COM_TRY_BEGIN

    if (!uri) {
        return E_INVALIDARG;
    }
    *uri = AllocBSTR(m_sipUri);
    return S_OK;

    COM_TRY_END(L"CSelf")
}

HRESULT STDMETHODCALLTYPE CSelf::GetContactInformation(
    UCCollaborationLib::ContactInformationType type,
    VARIANT* value)
{
    COM_TRY_BEGIN

    if (!value) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);

    // Delegate to the backing CContact if available
    if (m_contact) {
        return m_contact->GetContactInformation(type, value);
    }

    // No backing contact — return defaults
    std::memset(value, 0, sizeof(VARIANT));

    using CIT = UCCollaborationLib::ContactInformationType;
    switch (type) {
    case CIT::Availability:
        value->vt   = VT_I4;
        value->lVal = static_cast<long>(
            static_cast<int>(UCCollaborationLib::ContactAvailability::Offline));
        return S_OK;
    case CIT::Activity:
        value->vt   = VT_I4;
        value->lVal = static_cast<long>(
            static_cast<int>(UCCollaborationLib::ContactActivity::Offline));
        return S_OK;
    case CIT::DisplayName:
    case CIT::StatusText:
    case CIT::PhotoUrl:
        value->vt      = VT_BSTR;
        value->bstrVal = AllocBSTR(L"");
        return S_OK;
    default:
        return E_NOTIMPL;
    }

    COM_TRY_END(L"CSelf")
}

void CSelf::SetContact(CContact* contact) {
    std::lock_guard<std::mutex> lock(m_mutex);
    m_contact = contact;
}

BSTR CSelf::AllocBSTR(const std::wstring& str) {
#ifdef _WIN32
    return ::SysAllocString(str.c_str());
#else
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

// ═══════════════════════════════════════════════════════════════════════════
// CLyncClient
// ═══════════════════════════════════════════════════════════════════════════

CLyncClient::CLyncClient()
    : m_state(UCCollaborationLib::ClientState::Initializing)
{
}

CLyncClient::~CLyncClient() {
    if (m_self) {
        m_self->Release();
        m_self = nullptr;
    }
    if (m_contactManager) {
        m_contactManager->Release();
        m_contactManager = nullptr;
    }
}

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CLyncClient::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::ILyncClient*>(this));
    } else if (riid == UCCollaborationLib::IID_ILyncClient) {
        *ppvObject = static_cast<UCCollaborationLib::ILyncClient*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CLyncClient")
}

ULONG STDMETHODCALLTYPE CLyncClient::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CLyncClient::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── ILyncClient ───────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CLyncClient::get_State(
    UCCollaborationLib::ClientState* state)
{
    COM_TRY_BEGIN

    if (!state) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);
    *state = m_state;
    return S_OK;

    COM_TRY_END(L"CLyncClient")
}

HRESULT STDMETHODCALLTYPE CLyncClient::get_Self(
    UCCollaborationLib::ISelf** self)
{
    COM_TRY_BEGIN

    if (!self) {
        return E_INVALIDARG;
    }
    *self = nullptr;

    std::lock_guard<std::mutex> lock(m_mutex);

    // Lazy-create the CSelf instance
    if (!m_self) {
        m_self = new (std::nothrow) CSelf(m_uri);
        if (!m_self) {
            return E_OUTOFMEMORY;
        }
    }

    m_self->AddRef();
    *self = static_cast<UCCollaborationLib::ISelf*>(m_self);
    return S_OK;

    COM_TRY_END(L"CLyncClient")
}

HRESULT STDMETHODCALLTYPE CLyncClient::get_ContactManager(
    UCCollaborationLib::IContactManager** contactManager)
{
    COM_TRY_BEGIN

    if (!contactManager) {
        return E_INVALIDARG;
    }
    *contactManager = nullptr;

    std::lock_guard<std::mutex> lock(m_mutex);

    // Lazy-create the CContactManager instance
    if (!m_contactManager) {
        m_contactManager = new (std::nothrow) CContactManager();
        if (!m_contactManager) {
            return E_OUTOFMEMORY;
        }
    }

    m_contactManager->AddRef();
    *contactManager = static_cast<UCCollaborationLib::IContactManager*>(m_contactManager);
    return S_OK;

    COM_TRY_END(L"CLyncClient")
}

HRESULT STDMETHODCALLTYPE CLyncClient::get_Uri(BSTR* uri) {
    COM_TRY_BEGIN

    if (!uri) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);
    *uri = AllocBSTR(m_uri);
    return S_OK;

    COM_TRY_END(L"CLyncClient")
}

// ── Connection callback registration ──────────────────────────────────────

void CLyncClient::RegisterConnectionCallback() {
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (!provider) {
        return;
    }

    provider->SetConnectionStateCallback(
        [this](bool connected) {
            if (connected) {
                SetState(UCCollaborationLib::ClientState::SignedIn);
            } else {
                SetState(UCCollaborationLib::ClientState::SignedOut);
            }
        });
}

// ── Event sink management ─────────────────────────────────────────────────

void CLyncClient::AddSink(UCCollaborationLib::_ILyncClientEvents* sink) {
    if (!sink) return;
    std::lock_guard<std::mutex> lock(m_sinkMutex);
    m_sinks.push_back(sink);
}

void CLyncClient::RemoveSink(UCCollaborationLib::_ILyncClientEvents* sink) {
    if (!sink) return;
    std::lock_guard<std::mutex> lock(m_sinkMutex);
    m_sinks.erase(
        std::remove(m_sinks.begin(), m_sinks.end(), sink),
        m_sinks.end());
}

// ── Test helpers ──────────────────────────────────────────────────────────

void CLyncClient::SetState(UCCollaborationLib::ClientState newState) {
    {
        std::lock_guard<std::mutex> lock(m_mutex);
        if (m_state == newState) {
            return; // No change — skip event
        }
        m_state = newState;
    }
    FireOnStateChanged(newState);
}

UCCollaborationLib::ClientState CLyncClient::GetState() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    return m_state;
}

void CLyncClient::SetUri(const std::wstring& uri) {
    std::lock_guard<std::mutex> lock(m_mutex);
    m_uri = uri;
}

// ── Private helpers ───────────────────────────────────────────────────────

void CLyncClient::FireOnStateChanged(UCCollaborationLib::ClientState newState) {
    // Snapshot sinks under lock, then fire outside lock to avoid deadlocks
    std::vector<UCCollaborationLib::_ILyncClientEvents*> snapshot;
    {
        std::lock_guard<std::mutex> lock(m_sinkMutex);
        snapshot = m_sinks;
    }
    for (auto* sink : snapshot) {
        if (sink) {
            sink->OnStateChanged(newState);
        }
    }
}

BSTR CLyncClient::AllocBSTR(const std::wstring& str) {
#ifdef _WIN32
    return ::SysAllocString(str.c_str());
#else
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

} // namespace OutlookIMPlugin
