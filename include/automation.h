#pragma once
// CAutomation — COM class implementing IAutomation and IUnknown.
// Provides conversation automation, allowing Outlook to initiate IM sessions
// via IIMPresenceProvider::StartConversation().
// Validates: Requirements 8.1, 8.2, 8.3

#include "uc_collaboration_lib.h"
#include "com_error_handling.h"
#include "iim_presence_provider.h"
#include "presence_provider_factory.h"

#include <atomic>
#include <string>
#include <vector>

namespace OutlookIMPlugin {

class CAutomation : public UCCollaborationLib::IAutomation {
public:
    CAutomation();
    virtual ~CAutomation();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IAutomation ───────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE StartConversation(
        int modality, SAFEARRAY* uris, VARIANT context,
        IUnknown** asyncResult) override;

    // ── Simplified test helper ────────────────────────────────────────────
    // Bypasses SAFEARRAY parsing for testability on non-Windows platforms.
    HRESULT StartConversationSimple(int modality, const std::vector<std::wstring>& uris);

private:
    CAutomation(const CAutomation&) = delete;
    CAutomation& operator=(const CAutomation&) = delete;

    mutable std::mutex m_mutex;
    std::atomic<ULONG> m_refCount{1};
};

} // namespace OutlookIMPlugin
