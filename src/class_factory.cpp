// CClassFactory implementation.
// Creates CUCOfficeIntegration instances for the COM runtime.
// Validates: Requirements 1.3, 1.4, 1.5, 1.6

#include "class_factory.h"
#include "uc_office_integration.h"
#include "uc_collaboration_lib.h"
#include "logger.h"

#include <new>

namespace OutlookIMPlugin {

std::atomic<long> CClassFactory::s_lockCount{0};

CClassFactory::CClassFactory() = default;
CClassFactory::~CClassFactory() = default;

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CClassFactory::QueryInterface(
    REFIID riid, void** ppvObject)
{
    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<IClassFactory*>(this));
    } else if (riid == IID_IClassFactory) {
        *ppvObject = static_cast<IClassFactory*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;
}

ULONG STDMETHODCALLTYPE CClassFactory::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CClassFactory::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IClassFactory ─────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CClassFactory::CreateInstance(
    IUnknown* pUnkOuter, REFIID riid, void** ppvObject)
{
    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    // Aggregation is not supported
    if (pUnkOuter != nullptr) {
        return CLASS_E_NOAGGREGATION;
    }

    // Create a new CUCOfficeIntegration instance
    auto* obj = new (std::nothrow) CUCOfficeIntegration();
    if (!obj) {
        Logger::Instance().LogError(L"CClassFactory",
            L"CreateInstance: failed to allocate CUCOfficeIntegration");
        return E_OUTOFMEMORY;
    }

    // Query for the requested interface
    HRESULT hr = obj->QueryInterface(riid, ppvObject);
    // Release our initial reference; QI added one if successful
    obj->Release();

    if (SUCCEEDED(hr)) {
        Logger::Instance().LogInfo(L"CClassFactory",
            L"CreateInstance: created CUCOfficeIntegration successfully");
    }

    return hr;
}

HRESULT STDMETHODCALLTYPE CClassFactory::LockServer(BOOL fLock) {
    if (fLock) {
        ++s_lockCount;
    } else {
        --s_lockCount;
    }
    return S_OK;
}

long CClassFactory::GetLockCount() {
    return s_lockCount.load();
}

} // namespace OutlookIMPlugin
