// CAutomation implementation.
// Validates: Requirements 8.1, 8.2, 8.3

#include "automation.h"
#include "logger.h"

#include <cstring>

namespace OutlookIMPlugin {

CAutomation::CAutomation() = default;
CAutomation::~CAutomation() = default;

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CAutomation::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IAutomation*>(this));
    } else if (riid == UCCollaborationLib::IID_IAutomation) {
        *ppvObject = static_cast<UCCollaborationLib::IAutomation*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CAutomation")
}

ULONG STDMETHODCALLTYPE CAutomation::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CAutomation::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IAutomation ───────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CAutomation::StartConversation(
    int modality, SAFEARRAY* uris, VARIANT /*context*/,
    IUnknown** asyncResult)
{
    COM_TRY_BEGIN

    // Set asyncResult to nullptr (simplified — no async result object)
    if (asyncResult) {
        *asyncResult = nullptr;
    }

    std::lock_guard<std::mutex> lock(m_mutex);

    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (!provider || !provider->IsConnected()) {
        Logger::Instance().LogError(L"CAutomation",
            L"StartConversation failed: IM client not connected");
        return E_FAIL;
    }

    // Extract SIP URIs from SAFEARRAY
    std::vector<std::wstring> uriVector;

#ifdef _WIN32
    // On Windows, parse the real SAFEARRAY of BSTRs
    if (uris) {
        BSTR* pData = nullptr;
        HRESULT hr = SafeArrayAccessData(uris, reinterpret_cast<void**>(&pData));
        if (SUCCEEDED(hr) && pData) {
            long lBound = 0, uBound = 0;
            SafeArrayGetLBound(uris, 1, &lBound);
            SafeArrayGetUBound(uris, 1, &uBound);
            for (long i = lBound; i <= uBound; ++i) {
                if (pData[i]) {
                    uriVector.emplace_back(pData[i]);
                }
            }
            SafeArrayUnaccessData(uris);
        }
    }
#else
    // Non-Windows: SAFEARRAY is void*; simplified — treat as no-op for URI extraction.
    // Use StartConversationSimple() for testing.
    (void)uris;
#endif

    provider->StartConversation(modality, uriVector);

    Logger::Instance().LogInfo(L"CAutomation",
        L"StartConversation called with modality " +
        std::to_wstring(modality) + L", " +
        std::to_wstring(uriVector.size()) + L" URIs");

    return S_OK;

    COM_TRY_END(L"CAutomation")
}

// ── Simplified test helper ────────────────────────────────────────────────

HRESULT CAutomation::StartConversationSimple(
    int modality, const std::vector<std::wstring>& uris)
{
    COM_TRY_BEGIN

    std::lock_guard<std::mutex> lock(m_mutex);

    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (!provider || !provider->IsConnected()) {
        Logger::Instance().LogError(L"CAutomation",
            L"StartConversationSimple failed: IM client not connected");
        return E_FAIL;
    }

    provider->StartConversation(modality, uris);

    Logger::Instance().LogInfo(L"CAutomation",
        L"StartConversationSimple called with modality " +
        std::to_wstring(modality) + L", " +
        std::to_wstring(uris.size()) + L" URIs");

    return S_OK;

    COM_TRY_END(L"CAutomation")
}

} // namespace OutlookIMPlugin
