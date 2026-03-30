#pragma once
// CLocaleString — COM class implementing ILocaleString.
// Holds a localized text value and its associated LCID.
// Validates: Requirements 9.1, 9.2, 9.3

#include "uc_collaboration_lib.h"
#include <string>
#include <atomic>

namespace OutlookIMPlugin {

class CLocaleString : public UCCollaborationLib::ILocaleString {
public:
    // Construct with a specific text value and locale ID.
    CLocaleString(const std::wstring& value, LCID localeId);
    virtual ~CLocaleString() = default;

    // IUnknown
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG STDMETHODCALLTYPE AddRef() override;
    ULONG STDMETHODCALLTYPE Release() override;

    // ILocaleString
    HRESULT STDMETHODCALLTYPE get_Value(BSTR* value) override;
    HRESULT STDMETHODCALLTYPE get_LocaleId(LCID* localeId) override;

private:
    std::wstring value_;
    LCID localeId_;
    std::atomic<ULONG> refCount_{1};
};

} // namespace OutlookIMPlugin
