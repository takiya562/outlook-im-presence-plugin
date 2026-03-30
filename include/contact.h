#pragma once
// CContact — COM class implementing IContact2 (which extends IContact) and IUnknown.
// Encapsulates a PresenceData cache for a single contact identified by SIP URI.
// Validates: Requirements 4.1, 4.2, 4.3, 4.4

#include "uc_collaboration_lib.h"
#include "presence_data.h"
#include "com_error_handling.h"

#include <atomic>
#include <string>
#include <vector>
#include <algorithm>

namespace OutlookIMPlugin {

class CContact : public UCCollaborationLib::IContact2 {
public:
    // Construct with a SIP URI. Default presence is Offline.
    explicit CContact(const std::wstring& sipUri);
    virtual ~CContact();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IContact ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE GetContactInformation(
        UCCollaborationLib::ContactInformationType type,
        VARIANT* value) override;
    HRESULT STDMETHODCALLTYPE get_Uri(BSTR* uri) override;

    // ── IContact2 ─────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE GetContactInformationEx(
        UCCollaborationLib::ContactInformationType type,
        VARIANT* value) override;

    // ── Presence cache management (called by ContactManager) ──────────────
    void UpdatePresence(const PresenceData& data);

    // ── Simplified event sink mechanism ───────────────────────────────────
    void AddSink(UCCollaborationLib::_IContactEvents* sink);
    void RemoveSink(UCCollaborationLib::_IContactEvents* sink);
    void NotifyContactInformationChanged(
        UCCollaborationLib::ContactInformationType* changedTypes,
        int typeCount);

    // ── Accessors (for testing) ───────────────────────────────────────────
    const std::wstring& GetSipUri() const { return m_sipUri; }
    PresenceData GetPresenceData() const;

private:
    // Non-copyable
    CContact(const CContact&) = delete;
    CContact& operator=(const CContact&) = delete;

    // Helper: allocate a BSTR from a std::wstring (cross-platform stub)
    static BSTR AllocBSTR(const std::wstring& str);
    // Helper: free a BSTR
    static void FreeBSTR(BSTR bstr);

    std::wstring          m_sipUri;
    PresenceData          m_presence;
    mutable std::mutex    m_mutex;
    std::atomic<ULONG>    m_refCount{1};

    // Event sinks (simplified IConnectionPoint)
    std::vector<UCCollaborationLib::_IContactEvents*> m_sinks;
    std::mutex            m_sinkMutex;
};

} // namespace OutlookIMPlugin
