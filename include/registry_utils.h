#pragma once
// UpAndRunning registry state management utilities.
// Manages the HKCU\Software\IM Providers\<AppName>\UpAndRunning DWORD value.
// Validates: Requirements 1.3, 1.4, 1.5

#ifdef _WIN32
#include <windows.h>
#include <string>

namespace OutlookIMPlugin {
namespace RegistryUtils {

// Default application name used in registry paths
inline const wchar_t* GetAppName() {
    return L"OutlookIMPresencePlugin";
}

// Writes the UpAndRunning DWORD value under
// HKCU\Software\IM Providers\<AppName>\UpAndRunning
// Values: 0 = not running, 1 = starting, 2 = running
inline bool SetUpAndRunning(DWORD value) {
    std::wstring keyPath = L"Software\\IM Providers\\";
    keyPath += GetAppName();

    HKEY hKey = nullptr;
    LONG result = RegCreateKeyExW(
        HKEY_CURRENT_USER,
        keyPath.c_str(),
        0, nullptr,
        REG_OPTION_NON_VOLATILE,
        KEY_SET_VALUE,
        nullptr,
        &hKey,
        nullptr);

    if (result != ERROR_SUCCESS) {
        return false;
    }

    result = RegSetValueExW(
        hKey,
        L"UpAndRunning",
        0,
        REG_DWORD,
        reinterpret_cast<const BYTE*>(&value),
        sizeof(DWORD));

    RegCloseKey(hKey);
    return (result == ERROR_SUCCESS);
}

// Reads the current UpAndRunning DWORD value.
// Returns 0 if the key/value does not exist or on error.
inline DWORD GetUpAndRunning() {
    std::wstring keyPath = L"Software\\IM Providers\\";
    keyPath += GetAppName();

    HKEY hKey = nullptr;
    LONG result = RegOpenKeyExW(
        HKEY_CURRENT_USER,
        keyPath.c_str(),
        0,
        KEY_QUERY_VALUE,
        &hKey);

    if (result != ERROR_SUCCESS) {
        return 0;
    }

    DWORD value = 0;
    DWORD size = sizeof(DWORD);
    DWORD type = 0;
    result = RegQueryValueExW(
        hKey,
        L"UpAndRunning",
        nullptr,
        &type,
        reinterpret_cast<BYTE*>(&value),
        &size);

    RegCloseKey(hKey);

    if (result != ERROR_SUCCESS || type != REG_DWORD) {
        return 0;
    }
    return value;
}

} // namespace RegistryUtils
} // namespace OutlookIMPlugin

#else // !_WIN32

// Stub implementations for non-Windows builds (testing only)
#include <cstdint>

#ifndef DWORD_DEFINED_REGISTRY_UTILS
#define DWORD_DEFINED_REGISTRY_UTILS
// DWORD is already defined in win32_stubs.h for non-Windows builds
#endif

namespace OutlookIMPlugin {
namespace RegistryUtils {

inline const wchar_t* GetAppName() {
    return L"OutlookIMPresencePlugin";
}

// In-memory stub for testing on non-Windows platforms
namespace detail {
    inline unsigned long& UpAndRunningValue() {
        static unsigned long value = 0;
        return value;
    }
}

inline bool SetUpAndRunning(unsigned long value) {
    detail::UpAndRunningValue() = value;
    return true;
}

inline unsigned long GetUpAndRunning() {
    return detail::UpAndRunningValue();
}

} // namespace RegistryUtils
} // namespace OutlookIMPlugin

#endif // _WIN32
