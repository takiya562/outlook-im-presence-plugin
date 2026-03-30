// Property tests for CUCOfficeIntegration — GetAuthenticationInfo and GetInterface.
//
// Feature: outlook-im-presence-plugin, Property 2: GetAuthenticationInfo 格式正确性
// Feature: outlook-im-presence-plugin, Property 3: GetInterface 接口映射正确性

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>

#include "uc_office_integration.h"

#include <string>
#include <cstring>

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;

// Helper to free a BSTR allocated by our stub allocator
static void FreeBSTR(BSTR bstr) {
#ifdef _WIN32
    ::SysFreeString(bstr);
#else
    delete[] bstr;
#endif
}

// Helper to allocate a BSTR from a std::wstring (for test input)
static BSTR AllocTestBSTR(const std::wstring& str) {
#ifdef _WIN32
    return ::SysAllocString(str.c_str());
#else
    size_t len = str.size();
    wchar_t* bstr = new wchar_t[len + 1];
    std::memcpy(bstr, str.c_str(), len * sizeof(wchar_t));
    bstr[len] = L'\0';
    return bstr;
#endif
}

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 2: GetAuthenticationInfo 格式正确性
// Validates: Requirements 2.2
//
// For any random alphanumeric version string, GetAuthenticationInfo must
// return a string containing <authenticationinfo>, <version>, and
// </authenticationinfo> XML tags, with the version string inside <version>.
// ---------------------------------------------------------------------------

RC_GTEST_PROP(GetAuthenticationInfoFormat,
              ContainsRequiredXmlTagsAndVersion,
              ()) {
    // Generate a random alphanumeric version string
    auto versionStr = *rc::gen::nonEmpty(
        rc::gen::container<std::string>(
            rc::gen::oneOf(
                rc::gen::inRange('a', static_cast<char>('z' + 1)),
                rc::gen::inRange('A', static_cast<char>('Z' + 1)),
                rc::gen::inRange('0', static_cast<char>('9' + 1))
            )
        )
    );

    // Convert to wstring
    std::wstring wVersion;
    for (char c : versionStr) wVersion += static_cast<wchar_t>(c);

    // Allocate BSTR for the version input
    BSTR bstrVersion = AllocTestBSTR(wVersion);

    CUCOfficeIntegration obj;
    BSTR authInfo = nullptr;

    HRESULT hr = obj.GetAuthenticationInfo(bstrVersion, &authInfo);
    RC_ASSERT(hr == S_OK);
    bool authInfoNotNull = (authInfo != nullptr);
    RC_ASSERT(authInfoNotNull);

    std::wstring result(authInfo);

    // Verify required XML tags are present
    RC_ASSERT(result.find(L"<authenticationinfo>") != std::wstring::npos);
    RC_ASSERT(result.find(L"</authenticationinfo>") != std::wstring::npos);
    RC_ASSERT(result.find(L"<version>") != std::wstring::npos);

    // Verify the version string appears within <version> tags
    std::wstring expectedVersionTag = L"<version>" + wVersion + L"</version>";
    RC_ASSERT(result.find(expectedVersionTag) != std::wstring::npos);

    // Cleanup
    FreeBSTR(authInfo);
    FreeBSTR(bstrVersion);
}

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 3: GetInterface 接口映射正确性
// Validates: Requirements 2.3
//
// For each known interface name ("ILyncClient", "IAutomation"), GetInterface
// must return a non-null pointer, and QueryInterface on that pointer must
// succeed for the expected IID.
// ---------------------------------------------------------------------------

struct InterfaceMapping {
    const wchar_t* name;
    const GUID*    iid;
};

static const InterfaceMapping kKnownInterfaces[] = {
    { L"ILyncClient",  &IID_ILyncClient },
    { L"IAutomation",  &IID_IAutomation },
};

RC_GTEST_PROP(GetInterfaceMapping,
              ReturnsNonNullAndQueryInterfaceSucceeds,
              ()) {
    // Pick a random known interface
    int idx = *rc::gen::inRange(0, static_cast<int>(std::size(kKnownInterfaces)));
    const auto& mapping = kKnownInterfaces[idx];

    BSTR bstrName = AllocTestBSTR(mapping.name);

    CUCOfficeIntegration obj;
    IUnknown* pUnk = nullptr;

    HRESULT hr = obj.GetInterface(bstrName, &pUnk);
    RC_ASSERT(hr == S_OK);
    bool pUnkNotNull = (pUnk != nullptr);
    RC_ASSERT(pUnkNotNull);

    // QueryInterface on the returned pointer must succeed for the expected IID
    void* pSpecific = nullptr;
    hr = pUnk->QueryInterface(*mapping.iid, &pSpecific);
    RC_ASSERT(hr == S_OK);
    bool pSpecificNotNull = (pSpecific != nullptr);
    RC_ASSERT(pSpecificNotNull);

    // Cleanup
    if (pSpecific) static_cast<IUnknown*>(pSpecific)->Release();
    pUnk->Release();
    FreeBSTR(bstrName);
}
