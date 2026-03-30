#pragma once
// CClassFactory — COM class factory implementing IClassFactory and IUnknown.
// Creates CUCOfficeIntegration instances when requested by COM runtime.
// Thread-safe, ref-counted.
// Validates: Requirements 1.3, 1.4, 1.5, 1.6

#ifdef _WIN32
#include <windows.h>
#include <unknwn.h>
#else
#include "win32_stubs.h"
#endif

#include <atomic>

// Forward-declare IClassFactory for non-Windows builds
#ifndef _WIN32
struct IClassFactory : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE CreateInstance(
        IUnknown* pUnkOuter, REFIID riid, void** ppvObject) = 0;
    virtual HRESULT STDMETHODCALLTYPE LockServer(BOOL fLock) = 0;
};

static const GUID IID_IClassFactory =
    {0x00000001, 0x0000, 0x0000, {0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46}};
#endif

namespace OutlookIMPlugin {

class CClassFactory : public IClassFactory {
public:
    CClassFactory();
    virtual ~CClassFactory();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IClassFactory ─────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE CreateInstance(
        IUnknown* pUnkOuter, REFIID riid, void** ppvObject) override;
    HRESULT STDMETHODCALLTYPE LockServer(BOOL fLock) override;

    // Server lock count — used to determine when the server can shut down
    static long GetLockCount();

private:
    CClassFactory(const CClassFactory&) = delete;
    CClassFactory& operator=(const CClassFactory&) = delete;

    std::atomic<ULONG> m_refCount{1};
    static std::atomic<long> s_lockCount;
};

} // namespace OutlookIMPlugin
