#pragma once
// CUCOfficeIntegration — COM class implementing IUCOfficeIntegration and IUnknown.
// Entry point for Office IM integration. Provides authentication info,
// interface discovery (ILyncClient, IAutomation), supported features,
// and shutdown event notification via _IUCOfficeIntegrationEvents sinks.
// Validates: Requirements 2.1, 2.2, 2.3, 2.4, 2.5

#include "uc_collaboration_lib.h"
#include "com_error_handling.h"
#include "lync_client.h"
#include "automation.h"

#include <atomic>
#include <string>
#include <vector>
#include <algorithm>

namespace OutlookIMPlugin {

class CUCOfficeIntegration : public UCCollaborationLib::IUCOfficeIntegration {
public:
    CUCOfficeIntegration();
    virtual ~CUCOfficeIntegration();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IUCOfficeIntegration ──────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE GetAuthenticationInfo(
        BSTR version, BSTR* authInfo) override;
    HRESULT STDMETHODCALLTYPE GetInterface(
        BSTR interfaceName, IUnknown** ppInterface) override;
    HRESULT STDMETHODCALLTYPE GetSupportedFeatures(
        UCCollaborationLib::OIFeature* features) override;

    // ── Event sink management (_IUCOfficeIntegrationEvents) ───────────────
    void AddSink(UCCollaborationLib::_IUCOfficeIntegrationEvents* sink);
    void RemoveSink(UCCollaborationLib::_IUCOfficeIntegrationEvents* sink);

    // Fire OnShuttingDown on all registered sinks
    void FireOnShuttingDown();

private:
    CUCOfficeIntegration(const CUCOfficeIntegration&) = delete;
    CUCOfficeIntegration& operator=(const CUCOfficeIntegration&) = delete;

    static BSTR AllocBSTR(const std::wstring& str);

    // Lazy-created singleton sub-objects
    CLyncClient*  m_lyncClient  = nullptr;
    CAutomation*  m_automation  = nullptr;

    // Event sinks
    std::vector<UCCollaborationLib::_IUCOfficeIntegrationEvents*> m_sinks;

    mutable std::mutex m_mutex;
    std::mutex         m_sinkMutex;
    std::atomic<ULONG> m_refCount{1};
};

} // namespace OutlookIMPlugin
