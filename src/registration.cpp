// Registration implementation for the Outlook IM Presence Plugin.
// Always updates the in-memory store (for testing).
// On Windows, also performs real registry operations.
// Validates: Requirements 1.1, 1.2, 1.6

#include "registration.h"

namespace OutlookIMPlugin {
namespace Registration {

// ── Helper: update in-memory store ────────────────────────────────────────

static void StoreRegisterIMProvider() {
    auto& store = detail::GetStore();
    store.registerIMProviderCalls++;
    store.imProviderValues[L"FriendlyName"] = kFriendlyName;
    store.imProviderValues[L"ProcessName"] = kProcessName;
    store.imProviderValues[L"GUID"] = kCLSIDString;
    store.imProviderRegistered = true;
}

static void StoreSetDefaultIMApp() {
    auto& store = detail::GetStore();
    store.setDefaultIMAppCalls++;
    store.defaultIMApp = kAppName;
    store.defaultIMAppSet = true;
}

static void StoreRegisterCOMServer(const std::wstring& exePath) {
    auto& store = detail::GetStore();
    store.registerCOMServerCalls++;
    store.comServerExePath = exePath;
    store.comServerFriendlyName = kFriendlyName;
    store.comServerRegistered = true;
}

static void StoreUnregisterIMProvider() {
    auto& store = detail::GetStore();
    store.unregisterIMProviderCalls++;
    store.imProviderValues.clear();
    store.imProviderRegistered = false;
}

static void StoreUnregisterCOMServer() {
    auto& store = detail::GetStore();
    store.unregisterCOMServerCalls++;
    store.comServerExePath.clear();
    store.comServerFriendlyName.clear();
    store.comServerRegistered = false;
}

#ifdef _WIN32
// ═══════════════════════════════════════════════════════════════════════════
// Windows: real registry operations + in-memory store update
// ═══════════════════════════════════════════════════════════════════════════

bool RegisterIMProvider() {
    StoreRegisterIMProvider();

    std::wstring keyPath = L"Software\\IM Providers\\";
    keyPath += kAppName;

    HKEY hKey = nullptr;
    LONG result = RegCreateKeyExW(
        HKEY_LOCAL_MACHINE, keyPath.c_str(),
        0, nullptr, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE,
        nullptr, &hKey, nullptr);
    if (result != ERROR_SUCCESS) return false;

    std::wstring friendlyName(kFriendlyName);
    result = RegSetValueExW(hKey, L"FriendlyName", 0, REG_SZ,
        reinterpret_cast<const BYTE*>(friendlyName.c_str()),
        static_cast<DWORD>((friendlyName.size() + 1) * sizeof(wchar_t)));
    if (result != ERROR_SUCCESS) { RegCloseKey(hKey); return false; }

    std::wstring processName(kProcessName);
    result = RegSetValueExW(hKey, L"ProcessName", 0, REG_SZ,
        reinterpret_cast<const BYTE*>(processName.c_str()),
        static_cast<DWORD>((processName.size() + 1) * sizeof(wchar_t)));
    if (result != ERROR_SUCCESS) { RegCloseKey(hKey); return false; }

    std::wstring guidStr(kCLSIDString);
    result = RegSetValueExW(hKey, L"GUID", 0, REG_SZ,
        reinterpret_cast<const BYTE*>(guidStr.c_str()),
        static_cast<DWORD>((guidStr.size() + 1) * sizeof(wchar_t)));
    RegCloseKey(hKey);
    return (result == ERROR_SUCCESS);
}

bool SetDefaultIMApp() {
    StoreSetDefaultIMApp();

    HKEY hKey = nullptr;
    LONG result = RegCreateKeyExW(
        HKEY_CURRENT_USER, L"Software\\IM Providers",
        0, nullptr, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE,
        nullptr, &hKey, nullptr);
    if (result != ERROR_SUCCESS) return false;

    std::wstring appName(kAppName);
    result = RegSetValueExW(hKey, L"DefaultIMApp", 0, REG_SZ,
        reinterpret_cast<const BYTE*>(appName.c_str()),
        static_cast<DWORD>((appName.size() + 1) * sizeof(wchar_t)));
    RegCloseKey(hKey);
    return (result == ERROR_SUCCESS);
}

bool RegisterCOMServer(const std::wstring& exePath) {
    StoreRegisterCOMServer(exePath);

    std::wstring clsidKeyPath = L"CLSID\\";
    clsidKeyPath += kCLSIDString;

    HKEY hKey = nullptr;
    LONG result = RegCreateKeyExW(
        HKEY_CLASSES_ROOT, clsidKeyPath.c_str(),
        0, nullptr, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE,
        nullptr, &hKey, nullptr);
    if (result != ERROR_SUCCESS) return false;

    std::wstring friendlyName(kFriendlyName);
    RegSetValueExW(hKey, nullptr, 0, REG_SZ,
        reinterpret_cast<const BYTE*>(friendlyName.c_str()),
        static_cast<DWORD>((friendlyName.size() + 1) * sizeof(wchar_t)));
    RegCloseKey(hKey);

    std::wstring localServerPath = clsidKeyPath + L"\\LocalServer32";
    result = RegCreateKeyExW(
        HKEY_CLASSES_ROOT, localServerPath.c_str(),
        0, nullptr, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE,
        nullptr, &hKey, nullptr);
    if (result != ERROR_SUCCESS) return false;

    result = RegSetValueExW(hKey, nullptr, 0, REG_SZ,
        reinterpret_cast<const BYTE*>(exePath.c_str()),
        static_cast<DWORD>((exePath.size() + 1) * sizeof(wchar_t)));
    RegCloseKey(hKey);
    return (result == ERROR_SUCCESS);
}

bool UnregisterIMProvider() {
    StoreUnregisterIMProvider();

    std::wstring keyPath = L"Software\\IM Providers\\";
    keyPath += kAppName;
    LONG result = RegDeleteKeyW(HKEY_LOCAL_MACHINE, keyPath.c_str());
    return (result == ERROR_SUCCESS || result == ERROR_FILE_NOT_FOUND);
}

bool UnregisterCOMServer() {
    StoreUnregisterCOMServer();

    std::wstring clsidKeyPath = L"CLSID\\";
    clsidKeyPath += kCLSIDString;
    LONG result = RegDeleteKeyW(HKEY_CLASSES_ROOT, clsidKeyPath.c_str());
    return (result == ERROR_SUCCESS || result == ERROR_FILE_NOT_FOUND);
}

#else
// ═══════════════════════════════════════════════════════════════════════════
// Non-Windows: stub-only (in-memory store)
// ═══════════════════════════════════════════════════════════════════════════

bool RegisterIMProvider() { StoreRegisterIMProvider(); return true; }
bool SetDefaultIMApp() { StoreSetDefaultIMApp(); return true; }
bool RegisterCOMServer(const std::wstring& exePath) { StoreRegisterCOMServer(exePath); return true; }
bool UnregisterIMProvider() { StoreUnregisterIMProvider(); return true; }
bool UnregisterCOMServer() { StoreUnregisterCOMServer(); return true; }

#endif // _WIN32

} // namespace Registration
} // namespace OutlookIMPlugin
