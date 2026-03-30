// WinMain — Out-of-process COM server entry point.
// Registers CClassFactory with COM runtime, manages UpAndRunning state,
// and runs the message loop until shutdown.
// Validates: Requirements 1.3, 1.4, 1.5, 1.6
//
// NOTE: This file is the executable entry point and should NOT be compiled
// into the plugin_core static library. Build integration is handled in Task 17.

#ifdef _WIN32

#include <windows.h>
#include <objbase.h>

#include "class_factory.h"
#include "registry_utils.h"
#include "logger.h"

// CLSID for the OutlookIMPresencePlugin COM server
// {A7322B68-D6A2-4E11-A45C-E3B20B6A2C78}
// (matches IID_IUCOfficeIntegration from uc_collaboration_lib.h)
static const CLSID CLSID_UCOfficeIntegration =
    {0xA7322B68, 0xD6A2, 0x4E11, {0xA4, 0x5C, 0xE3, 0xB2, 0x0B, 0x6A, 0x2C, 0x78}};

int WINAPI WinMain(
    HINSTANCE /*hInstance*/,
    HINSTANCE /*hPrevInstance*/,
    LPSTR     /*lpCmdLine*/,
    int       /*nCmdShow*/)
{
    using namespace OutlookIMPlugin;

    // Initialize COM in STA mode (required for Office IM integration)
    HRESULT hr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(hr)) {
        return 1;
    }

    // Set UpAndRunning to 1 (starting)
    RegistryUtils::SetUpAndRunning(1);

    Logger::Instance().LogInfo(L"WinMain", L"COM server starting");

    // Create class factory and register with COM
    auto* factory = new (std::nothrow) CClassFactory();
    if (!factory) {
        RegistryUtils::SetUpAndRunning(0);
        CoUninitialize();
        return 1;
    }

    DWORD regCookie = 0;
    hr = CoRegisterClassObject(
        CLSID_UCOfficeIntegration,
        static_cast<IUnknown*>(static_cast<IClassFactory*>(factory)),
        CLSCTX_LOCAL_SERVER,
        REGCLS_MULTIPLEUSE,
        &regCookie);

    if (FAILED(hr)) {
        Logger::Instance().LogError(L"WinMain",
            L"CoRegisterClassObject failed");
        factory->Release();
        RegistryUtils::SetUpAndRunning(0);
        CoUninitialize();
        return 1;
    }

    // Set UpAndRunning to 2 (running)
    RegistryUtils::SetUpAndRunning(2);

    Logger::Instance().LogInfo(L"WinMain", L"COM server running");

    // Message loop — keeps the COM server alive
    MSG msg;
    while (GetMessage(&msg, nullptr, 0, 0) > 0) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    // Shutdown
    Logger::Instance().LogInfo(L"WinMain", L"COM server shutting down");

    RegistryUtils::SetUpAndRunning(0);
    CoRevokeClassObject(regCookie);
    factory->Release();
    CoUninitialize();

    return 0;
}

#endif // _WIN32
