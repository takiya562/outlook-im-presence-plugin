// CContactSubscription implementation — IContactSubscription COM class.
// Validates: Requirements 5.1, 5.2, 5.3, 5.5

#include "contact_subscription.h"
#include "presence_provider_factory.h"

namespace OutlookIMPlugin {

// ── Construction / Destruction ────────────────────────────────────────────

CContactSubscription::CContactSubscription() = default;

CContactSubscription::~CContactSubscription() {
    // Release all held contact references
    std::lock_guard<std::mutex> lock(m_mutex);
    for (auto* c : m_contacts) {
        if (c) {
            c->Release();
        }
    }
    m_contacts.clear();
}

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContactSubscription::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IContactSubscription*>(this));
    } else if (riid == UCCollaborationLib::IID_IContactSubscription) {
        *ppvObject = static_cast<UCCollaborationLib::IContactSubscription*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CContactSubscription")
}

ULONG STDMETHODCALLTYPE CContactSubscription::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CContactSubscription::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IContactSubscription ──────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContactSubscription::AddContact(
    UCCollaborationLib::IContact* contact)
{
    COM_TRY_BEGIN

    if (!contact) {
        return E_INVALIDARG;
    }

    // Cast to our concrete CContact type
    auto* ccontact = static_cast<CContact*>(contact);
    ccontact->AddRef();

    std::lock_guard<std::mutex> lock(m_mutex);
    m_contacts.push_back(ccontact);

    return S_OK;

    COM_TRY_END(L"CContactSubscription")
}

HRESULT STDMETHODCALLTYPE CContactSubscription::Subscribe(
    UCCollaborationLib::ContactSubscriptionRefreshRate /*refreshRate*/)
{
    COM_TRY_BEGIN

    std::lock_guard<std::mutex> lock(m_mutex);

    // Collect SIP URIs from all contacts in the subscription list
    std::vector<std::wstring> uris;
    uris.reserve(m_contacts.size());
    for (auto* c : m_contacts) {
        uris.push_back(c->GetSipUri());
    }

    // Register with the presence provider
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (provider) {
        provider->Subscribe(uris);
    }

    m_subscribed = true;
    return S_OK;

    COM_TRY_END(L"CContactSubscription")
}

HRESULT STDMETHODCALLTYPE CContactSubscription::Unsubscribe() {
    COM_TRY_BEGIN

    std::lock_guard<std::mutex> lock(m_mutex);

    if (!m_subscribed) {
        return S_FALSE;
    }

    // Collect SIP URIs to unsubscribe
    std::vector<std::wstring> uris;
    uris.reserve(m_contacts.size());
    for (auto* c : m_contacts) {
        uris.push_back(c->GetSipUri());
    }

    // Unregister from the presence provider
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (provider) {
        provider->Unsubscribe(uris);
    }

    m_subscribed = false;
    return S_OK;

    COM_TRY_END(L"CContactSubscription")
}

// ── Accessors (for testing) ───────────────────────────────────────────────

size_t CContactSubscription::GetContactCount() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    return m_contacts.size();
}

std::vector<std::wstring> CContactSubscription::GetContactUris() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    std::vector<std::wstring> uris;
    uris.reserve(m_contacts.size());
    for (auto* c : m_contacts) {
        uris.push_back(c->GetSipUri());
    }
    return uris;
}

bool CContactSubscription::IsSubscribed() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    return m_subscribed;
}

} // namespace OutlookIMPlugin
