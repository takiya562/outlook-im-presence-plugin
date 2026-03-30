#pragma once
// CContactSubscription — COM class implementing IContactSubscription and IUnknown.
// Manages a list of contacts and their presence subscription lifecycle.
// Validates: Requirements 5.1, 5.2, 5.3, 5.5

#include "uc_collaboration_lib.h"
#include "com_error_handling.h"
#include "contact.h"

#include <atomic>
#include <string>
#include <vector>

namespace OutlookIMPlugin {

class CContactSubscription : public UCCollaborationLib::IContactSubscription {
public:
    CContactSubscription();
    virtual ~CContactSubscription();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IContactSubscription ──────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE AddContact(
        UCCollaborationLib::IContact* contact) override;
    HRESULT STDMETHODCALLTYPE Subscribe(
        UCCollaborationLib::ContactSubscriptionRefreshRate refreshRate) override;
    HRESULT STDMETHODCALLTYPE Unsubscribe() override;

    // ── Accessors (for testing) ───────────────────────────────────────────
    size_t GetContactCount() const;
    std::vector<std::wstring> GetContactUris() const;
    bool IsSubscribed() const;

private:
    // Non-copyable
    CContactSubscription(const CContactSubscription&) = delete;
    CContactSubscription& operator=(const CContactSubscription&) = delete;

    std::vector<CContact*>  m_contacts;
    bool                    m_subscribed = false;
    mutable std::mutex      m_mutex;
    std::atomic<ULONG>      m_refCount{1};
};

} // namespace OutlookIMPlugin
