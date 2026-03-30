// CContactManager implementation — IContactManager COM class.
// Validates: Requirements 3.4, 4.1, 5.1

#include "contact_manager.h"
#include "group.h"
#include "presence_provider_factory.h"

#include <new>

namespace OutlookIMPlugin {

// ── Construction / Destruction ────────────────────────────────────────────

CContactManager::CContactManager() = default;

CContactManager::~CContactManager() {
    std::lock_guard<std::mutex> lock(m_cacheMutex);
    for (auto& [uri, contact] : m_contactCache) {
        if (contact) {
            contact->Release();
        }
    }
    m_contactCache.clear();
}

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContactManager::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IContactManager*>(this));
    } else if (riid == UCCollaborationLib::IID_IContactManager) {
        *ppvObject = static_cast<UCCollaborationLib::IContactManager*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CContactManager")
}

ULONG STDMETHODCALLTYPE CContactManager::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CContactManager::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IContactManager ──────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CContactManager::GetContactByUri(
    BSTR uri, UCCollaborationLib::IContact** contact)
{
    COM_TRY_BEGIN

    if (!uri || !contact) {
        return E_INVALIDARG;
    }
    *contact = nullptr;

    std::wstring key(uri);

    std::lock_guard<std::mutex> lock(m_cacheMutex);

    auto it = m_contactCache.find(key);
    if (it != m_contactCache.end()) {
        it->second->AddRef();
        *contact = static_cast<UCCollaborationLib::IContact*>(it->second);
        return S_OK;
    }

    // Create a new CContact and cache it
    CContact* newContact = new (std::nothrow) CContact(key);
    if (!newContact) {
        return E_OUTOFMEMORY;
    }

    // One ref for the cache
    m_contactCache[key] = newContact;

    // AddRef for the caller
    newContact->AddRef();
    *contact = static_cast<UCCollaborationLib::IContact*>(newContact);
    return S_OK;

    COM_TRY_END(L"CContactManager")
}

HRESULT STDMETHODCALLTYPE CContactManager::CreateSubscription(
    UCCollaborationLib::IContactSubscription** subscription)
{
    COM_TRY_BEGIN

    if (!subscription) {
        return E_INVALIDARG;
    }
    *subscription = nullptr;

    CContactSubscription* sub = new (std::nothrow) CContactSubscription();
    if (!sub) {
        return E_OUTOFMEMORY;
    }

    *subscription = static_cast<UCCollaborationLib::IContactSubscription*>(sub);
    return S_OK;

    COM_TRY_END(L"CContactManager")
}

HRESULT STDMETHODCALLTYPE CContactManager::Lookup(
    BSTR uri, UCCollaborationLib::IContact** contact)
{
    // Delegate to GetContactByUri for compatibility
    return GetContactByUri(uri, contact);
}

HRESULT STDMETHODCALLTYPE CContactManager::get_Groups(
    UCCollaborationLib::IGroupCollection** groups)
{
    COM_TRY_BEGIN

    if (!groups) {
        return E_INVALIDARG;
    }
    *groups = nullptr;

    CGroupCollection* collection = CGroupCollection::CreateFromProvider(this);
    if (!collection) {
        return E_OUTOFMEMORY;
    }

    *groups = static_cast<UCCollaborationLib::IGroupCollection*>(collection);
    return S_OK;

    COM_TRY_END(L"CContactManager")
}

// ── Accessors (for testing) ───────────────────────────────────────────────

size_t CContactManager::GetCachedContactCount() const {
    std::lock_guard<std::mutex> lock(m_cacheMutex);
    return m_contactCache.size();
}

// ── Presence callback registration ───────────────────────────────────────

void CContactManager::RegisterPresenceCallback() {
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (!provider) {
        return;
    }

    // Register our OnPresenceUpdate as the callback.
    // NOTE: In a real COM STA scenario, the callback from the provider's
    // worker thread would use PostMessage to marshal the call onto the STA
    // thread before updating COM objects and firing events. For testability,
    // we invoke the handler synchronously here.
    provider->SetPresenceUpdateCallback(
        [this](const std::wstring& sipUri, const PresenceData& data) {
            OnPresenceUpdate(sipUri, data);
        });
}

void CContactManager::OnPresenceUpdate(const std::wstring& sipUri, const PresenceData& data) {
    CContact* contact = nullptr;

    {
        std::lock_guard<std::mutex> lock(m_cacheMutex);
        auto it = m_contactCache.find(sipUri);
        if (it == m_contactCache.end()) {
            return; // Contact not in cache — nothing to update
        }
        contact = it->second;
    }

    // Update the contact's cached presence data
    contact->UpdatePresence(data);

    // Notify Office via OnContactInformationChanged with the changed types.
    // Availability, Activity, DisplayName, StatusText, and PhotoUrl may all change.
    UCCollaborationLib::ContactInformationType changedTypes[] = {
        UCCollaborationLib::ContactInformationType::Availability,
        UCCollaborationLib::ContactInformationType::Activity,
        UCCollaborationLib::ContactInformationType::DisplayName,
        UCCollaborationLib::ContactInformationType::StatusText,
        UCCollaborationLib::ContactInformationType::PhotoUrl,
    };
    contact->NotifyContactInformationChanged(changedTypes, 5);
}

} // namespace OutlookIMPlugin
