#pragma once
// Registration functions for the Outlook IM Presence Plugin.
// Handles IM Provider registration, DefaultIMApp setting, and COM server CLSID registration.
//
// On Windows, the real registry operations are performed.
// On all platforms, an in-memory stub store is maintained for testing.
// Validates: Requirements 1.1, 1.2, 1.6

#include <string>
#include <map>

#ifdef _WIN32
#include <windows.h>
#else
#include "win32_stubs.h"
#endif

namespace OutlookIMPlugin {
namespace Registration {

// ── Constants ─────────────────────────────────────────────────────────────

inline const wchar_t* kAppName = L"OutlookIMPresencePlugin";
inline const wchar_t* kFriendlyName = L"Outlook IM Presence Plugin";
inline const wchar_t* kProcessName = L"OutlookIMPresencePlugin.exe";
inline const wchar_t* kCLSIDString = L"{A7322B68-D6A2-4E11-A45C-E3B20B6A2C78}";

// ── In-memory store for testing ───────────────────────────────────────────

namespace detail {

struct RegistryStore {
    std::map<std::wstring, std::wstring> imProviderValues;
    bool imProviderRegistered = false;

    std::wstring defaultIMApp;
    bool defaultIMAppSet = false;

    std::wstring comServerExePath;
    std::wstring comServerFriendlyName;
    bool comServerRegistered = false;

    int registerIMProviderCalls = 0;
    int setDefaultIMAppCalls = 0;
    int registerCOMServerCalls = 0;
    int unregisterIMProviderCalls = 0;
    int unregisterCOMServerCalls = 0;

    void Reset() {
        imProviderValues.clear();
        imProviderRegistered = false;
        defaultIMApp.clear();
        defaultIMAppSet = false;
        comServerExePath.clear();
        comServerFriendlyName.clear();
        comServerRegistered = false;
        registerIMProviderCalls = 0;
        setDefaultIMAppCalls = 0;
        registerCOMServerCalls = 0;
        unregisterIMProviderCalls = 0;
        unregisterCOMServerCalls = 0;
    }
};

inline RegistryStore& GetStore() {
    static RegistryStore store;
    return store;
}

} // namespace detail

// ── Registration Functions ────────────────────────────────────────────────

// Writes FriendlyName, ProcessName, GUID to
// HKLM\Software\IM Providers\<AppName>
bool RegisterIMProvider();

// Sets HKCU\Software\IM Providers\DefaultIMApp to the app name
bool SetDefaultIMApp();

// Registers the CLSID in the registry for out-of-process COM server.
// exePath: full path to the plugin executable
bool RegisterCOMServer(const std::wstring& exePath);

// Removes the IM provider registration from
// HKLM\Software\IM Providers\<AppName>
bool UnregisterIMProvider();

// Removes the COM server CLSID registration
bool UnregisterCOMServer();

} // namespace Registration
} // namespace OutlookIMPlugin
