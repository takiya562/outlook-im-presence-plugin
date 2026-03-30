#pragma once
// COM error handling macros and utility functions.
// Catches C++ exceptions in COM interface methods and maps them to HRESULT codes.

#include "win32_stubs.h"
#include "logger.h"

#include <cstring>
#include <stdexcept>
#include <string>

namespace OutlookIMPlugin {

// Convert a caught std::exception to the appropriate HRESULT.
inline HRESULT ExceptionToHResult(const std::exception& e) {
    if (dynamic_cast<const std::invalid_argument*>(&e)) {
        return E_INVALIDARG;
    }
    if (dynamic_cast<const std::out_of_range*>(&e)) {
        return E_BOUNDS;
    }
    if (dynamic_cast<const std::bad_alloc*>(&e)) {
        return E_OUTOFMEMORY;
    }
    return E_FAIL;
}

// Handle an unknown (non-std::exception) exception.
inline HRESULT HandleUnknownException() {
    return E_UNEXPECTED;
}

} // namespace OutlookIMPlugin

// Open a try block for a COM method body.
#define COM_TRY_BEGIN try {

// Close the try block, catch exceptions, log them, and return the mapped HRESULT.
// `module` should be a wide-string literal identifying the calling component, e.g. L"CContact".
#define COM_TRY_END(module)                                                         \
    } catch (const std::exception& ex) {                                            \
        HRESULT _hr = OutlookIMPlugin::ExceptionToHResult(ex);                      \
        OutlookIMPlugin::Logger::Instance().LogError(                               \
            module,                                                                 \
            std::wstring(L"Exception: ") +                                          \
                std::wstring(ex.what(), ex.what() + std::strlen(ex.what())));        \
        return _hr;                                                                 \
    } catch (...) {                                                                 \
        HRESULT _hr = OutlookIMPlugin::HandleUnknownException();                    \
        OutlookIMPlugin::Logger::Instance().LogError(                               \
            module, L"Unknown exception caught");                                   \
        return _hr;                                                                 \
    }
