#pragma once
// CContactManager — COM class implementing IContactManager and IUnknown.
// Manages contact lookup/caching, subscription creation, and group access.
// Validates: Requirements 3.4, 4.1, 5.1

#include "uc_collaboration_lib.h"
#include "com_error_handling.h"
#include "contact.h"
#include "contact_subscription.h"
#include "iim_presence_provider.h"
#include "presence_provider_factory.h"
#include "group.h"

#include <atomic>
#include <memory>
#include <string>
#include <unordered_map>

namespace OutlookIMPlugin {

class CContactManager : public UCCollaborationLib::IContactManager {
public:
    CContactManager();
    virtual ~CContactManager();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IContactManager ───────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE GetContactByUri(
        BSTR uri, UCCollaborationLib::IContact** contact) override;
    HRESULT STDMETHODCALLTYPE CreateSubscription(
        UCCollaborationLib::IContactSubscription** subscription) override;
    HRESULT STDMETHODCALLTYPE Lookup(
        BSTR uri, UCCollaborationLib::IContact** contact) override;
    HRESULT STDMETHODCALLTYPE get_Groups(
        UCCollaborationLib::IGroupCollection** groups) override;

    // ── Presence callback registration ───────────────────────────────────
    // Registers a PresenceUpdateCallback with the current IIMPresenceProvider.
    // When the provider pushes a presence update, OnPresenceUpdate is invoked.
    void RegisterPresenceCallback();

    // Internal handler invoked when the provider fires a presence update.
    // Looks up the CContact in the cache, updates its presence, and fires
    // OnContactInformationChanged to notify Office.
    // NOTE: In production, PostMessage should be used to marshal this callback
    // onto the STA thread. For testability, this is called synchronously.
    void OnPresenceUpdate(const std::wstring& sipUri, const PresenceData& data);

    // ── Accessors (for testing) ───────────────────────────────────────────
    size_t GetCachedContactCount() const;

private:
    // Non-copyable
    CContactManager(const CContactManager&) = delete;
    CContactManager& operator=(const CContactManager&) = delete;

    std::unordered_map<std::wstring, CContact*> m_contactCache;
    mutable std::mutex                          m_cacheMutex;
    std::atomic<ULONG>                          m_refCount{1};
};

} // namespace OutlookIMPlugin
