#pragma once
// CLyncClient — COM class implementing ILyncClient and IUnknown.
// CSelf — COM class implementing ISelf and IUnknown.
// CLyncClient acts as the IM client proxy, managing state, self-user,
// contact manager, and event sinks for _ILyncClientEvents.
// Validates: Requirements 3.1, 3.2, 3.3, 3.4, 3.5, 6.2, 6.3

#include "uc_collaboration_lib.h"
#include "com_error_handling.h"
#include "contact.h"
#include "contact_manager.h"
#include "iim_presence_provider.h"
#include "presence_provider_factory.h"

#include <atomic>
#include <string>
#include <vector>
#include <algorithm>

namespace OutlookIMPlugin {

// Forward declaration
class CLyncClient;

// ── CSelf ─────────────────────────────────────────────────────────────────
// Represents the currently signed-in user. Mainly a wrapper that delegates
// GetContactInformation to the user's CContact object (or returns defaults).

class CSelf : public UCCollaborationLib::ISelf {
public:
    explicit CSelf(const std::wstring& sipUri);
    virtual ~CSelf();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── ISelf ─────────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE get_Uri(BSTR* uri) override;
    HRESULT STDMETHODCALLTYPE GetContactInformation(
        UCCollaborationLib::ContactInformationType type,
        VARIANT* value) override;

    // ── Accessors ─────────────────────────────────────────────────────────
    const std::wstring& GetSipUri() const { return m_sipUri; }

    // Set the backing CContact for delegation (does not AddRef — caller manages lifetime)
    void SetContact(CContact* contact);

private:
    CSelf(const CSelf&) = delete;
    CSelf& operator=(const CSelf&) = delete;

    static BSTR AllocBSTR(const std::wstring& str);

    std::wstring       m_sipUri;
    CContact*          m_contact = nullptr;
    mutable std::mutex m_mutex;
    std::atomic<ULONG> m_refCount{1};
};

// ── CLyncClient ───────────────────────────────────────────────────────────
// IM client proxy implementing ILyncClient. Manages client state, self-user,
// contact manager, and _ILyncClientEvents sinks.

class CLyncClient : public UCCollaborationLib::ILyncClient {
public:
    CLyncClient();
    virtual ~CLyncClient();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── ILyncClient ───────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE get_State(UCCollaborationLib::ClientState* state) override;
    HRESULT STDMETHODCALLTYPE get_Self(UCCollaborationLib::ISelf** self) override;
    HRESULT STDMETHODCALLTYPE get_ContactManager(
        UCCollaborationLib::IContactManager** contactManager) override;
    HRESULT STDMETHODCALLTYPE get_Uri(BSTR* uri) override;

    // ── Connection callback registration ──────────────────────────────────
    // Registers a ConnectionStateCallback with the current IIMPresenceProvider.
    // When the callback fires: connected=true → State=SignedIn,
    //                          connected=false → State=SignedOut.
    void RegisterConnectionCallback();

    // ── Event sink management (_ILyncClientEvents) ────────────────────────
    void AddSink(UCCollaborationLib::_ILyncClientEvents* sink);
    void RemoveSink(UCCollaborationLib::_ILyncClientEvents* sink);

    // ── Test helpers ──────────────────────────────────────────────────────
    void SetState(UCCollaborationLib::ClientState newState);
    UCCollaborationLib::ClientState GetState() const;

    // Set the SIP URI for the current user
    void SetUri(const std::wstring& uri);

private:
    CLyncClient(const CLyncClient&) = delete;
    CLyncClient& operator=(const CLyncClient&) = delete;

    static BSTR AllocBSTR(const std::wstring& str);

    // Fire OnStateChanged on all registered sinks
    void FireOnStateChanged(UCCollaborationLib::ClientState newState);

    UCCollaborationLib::ClientState m_state;
    std::wstring                    m_uri;

    CSelf*                          m_self = nullptr;
    CContactManager*                m_contactManager = nullptr;

    std::vector<UCCollaborationLib::_ILyncClientEvents*> m_sinks;
    mutable std::mutex              m_mutex;
    std::mutex                      m_sinkMutex;
    std::atomic<ULONG>              m_refCount{1};
};

} // namespace OutlookIMPlugin
