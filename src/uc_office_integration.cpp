// CUCOfficeIntegration implementation.
// Validates: Requirements 2.1, 2.2, 2.3, 2.4, 2.5

#include "uc_office_integration.h"
#include "logger.h"

#include <cstring>
#include <new>
#include <string>
#include <sstream>

namespace OutlookIMPlugin {

CUCOfficeIntegration::CUCOfficeIntegration() = default;

CUCOfficeIntegration::~CUCOfficeIntegration() {
    if (m_lyncClient) {
        m_lyncClient->Release();
        m_lyncClient = nullptr;
    }
    if (m_automation) {
        m_automation->Release();
        m_automation = nullptr;
    }
}

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CUCOfficeIntegration::QueryInterface(
    REFIID riid, void** ppvObject)
{
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IUCOfficeIntegration*>(this));
    } else if (riid == UCCollaborationLib::IID_IUCOfficeIntegration) {
        *ppvObject = static_cast<UCCollaborationLib::IUCOfficeIntegration*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CUCOfficeIntegration")
}

ULONG STDMETHODCALLTYPE CUCOfficeIntegration::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CUCOfficeIntegration::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IUCOfficeIntegration ──────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CUCOfficeIntegration::GetAuthenticationInfo(
    BSTR version, BSTR* authInfo)
{
    COM_TRY_BEGIN

    if (!authInfo) {
        return E_INVALIDARG;
    }
    *authInfo = nullptr;

    // Build version string from the BSTR parameter (may be null)
    std::wstring versionStr;
    if (version) {
        versionStr = version;
    }

    // Construct XML: <authenticationinfo><version>X</version></authenticationinfo>
    std::wstring xml = L"<authenticationinfo><version>"
                     + versionStr
                     + L"</version></authenticationinfo>";

    *authInfo = AllocBSTR(xml);
    if (!*authInfo) {
        return E_OUTOFMEMORY;
    }

    Logger::Instance().LogInfo(L"CUCOfficeIntegration",
        L"GetAuthenticationInfo called with version: " + versionStr);

    return S_OK;

    COM_TRY_END(L"CUCOfficeIntegration")
}

HRESULT STDMETHODCALLTYPE CUCOfficeIntegration::GetInterface(
    BSTR interfaceName, IUnknown** ppInterface)
{
    COM_TRY_BEGIN

    if (!ppInterface) {
        return E_INVALIDARG;
    }
    *ppInterface = nullptr;

    if (!interfaceName) {
        return E_INVALIDARG;
    }

    std::wstring name(interfaceName);

    std::lock_guard<std::mutex> lock(m_mutex);

    if (name == L"ILyncClient") {
        // Lazy-create CLyncClient singleton
        if (!m_lyncClient) {
            m_lyncClient = new (std::nothrow) CLyncClient();
            if (!m_lyncClient) {
                return E_OUTOFMEMORY;
            }
        }
        m_lyncClient->AddRef();
        *ppInterface = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::ILyncClient*>(m_lyncClient));

        Logger::Instance().LogInfo(L"CUCOfficeIntegration",
            L"GetInterface: returning ILyncClient");
        return S_OK;
    }

    if (name == L"IAutomation") {
        // Lazy-create CAutomation singleton
        if (!m_automation) {
            m_automation = new (std::nothrow) CAutomation();
            if (!m_automation) {
                return E_OUTOFMEMORY;
            }
        }
        m_automation->AddRef();
        *ppInterface = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IAutomation*>(m_automation));

        Logger::Instance().LogInfo(L"CUCOfficeIntegration",
            L"GetInterface: returning IAutomation");
        return S_OK;
    }

    // Unknown interface name
    Logger::Instance().LogWarn(L"CUCOfficeIntegration",
        L"GetInterface: unknown interface name: " + name);
    return E_NOINTERFACE;

    COM_TRY_END(L"CUCOfficeIntegration")
}

HRESULT STDMETHODCALLTYPE CUCOfficeIntegration::GetSupportedFeatures(
    UCCollaborationLib::OIFeature* features)
{
    COM_TRY_BEGIN

    if (!features) {
        return E_INVALIDARG;
    }

    *features = UCCollaborationLib::oiFeaturePresence;
    return S_OK;

    COM_TRY_END(L"CUCOfficeIntegration")
}

// ── Event sink management ─────────────────────────────────────────────────

void CUCOfficeIntegration::AddSink(
    UCCollaborationLib::_IUCOfficeIntegrationEvents* sink)
{
    if (!sink) return;
    std::lock_guard<std::mutex> lock(m_sinkMutex);
    m_sinks.push_back(sink);
}

void CUCOfficeIntegration::RemoveSink(
    UCCollaborationLib::_IUCOfficeIntegrationEvents* sink)
{
    if (!sink) return;
    std::lock_guard<std::mutex> lock(m_sinkMutex);
    m_sinks.erase(
        std::remove(m_sinks.begin(), m_sinks.end(), sink),
        m_sinks.end());
}

void CUCOfficeIntegration::FireOnShuttingDown() {
    // Snapshot sinks under lock, then fire outside lock to avoid deadlocks
    std::vector<UCCollaborationLib::_IUCOfficeIntegrationEvents*> snapshot;
    {
        std::lock_guard<std::mutex> lock(m_sinkMutex);
        snapshot = m_sinks;
    }
    for (auto* sink : snapshot) {
        if (sink) {
            sink->OnShuttingDown();
        }
    }
}

// ── Private helpers ───────────────────────────────────────────────────────

BSTR CUCOfficeIntegration::AllocBSTR(const std::wstring& str) {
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
