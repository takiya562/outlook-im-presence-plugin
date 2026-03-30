// Unit tests for CUCOfficeIntegration.
// Validates: Requirements 2.1, 2.2, 2.3, 2.4, 2.5

#include <gtest/gtest.h>
#include "uc_office_integration.h"

#include <cstring>
#include <string>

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

// ── QueryInterface ────────────────────────────────────────────────────────

TEST(CUCOfficeIntegrationTest, QueryInterface_IUnknown) {
    CUCOfficeIntegration obj;
    void* pv = nullptr;
    HRESULT hr = obj.QueryInterface(IID_IUnknown, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
}

TEST(CUCOfficeIntegrationTest, QueryInterface_IUCOfficeIntegration) {
    CUCOfficeIntegration obj;
    void* pv = nullptr;
    HRESULT hr = obj.QueryInterface(IID_IUCOfficeIntegration, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
}

TEST(CUCOfficeIntegrationTest, QueryInterface_UnknownIID) {
    CUCOfficeIntegration obj;
    void* pv = nullptr;
    GUID bogus = {0x12345678, 0x1234, 0x1234, {0,0,0,0,0,0,0,0}};
    HRESULT hr = obj.QueryInterface(bogus, &pv);
    EXPECT_EQ(hr, E_NOINTERFACE);
    EXPECT_EQ(pv, nullptr);
}

TEST(CUCOfficeIntegrationTest, QueryInterface_NullOutput) {
    CUCOfficeIntegration obj;
    HRESULT hr = obj.QueryInterface(IID_IUnknown, nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

// ── AddRef / Release ──────────────────────────────────────────────────────

TEST(CUCOfficeIntegrationTest, RefCounting) {
    auto* obj = new CUCOfficeIntegration();
    ULONG c1 = obj->AddRef();  // 2
    EXPECT_EQ(c1, 2u);
    ULONG c2 = obj->AddRef();  // 3
    EXPECT_EQ(c2, 3u);
    obj->Release();             // 2
    obj->Release();             // 1
    obj->Release();             // 0 → deleted
}

// ── GetAuthenticationInfo ─────────────────────────────────────────────────

TEST(CUCOfficeIntegrationTest, GetAuthenticationInfo_ReturnsXML) {
    CUCOfficeIntegration obj;
    BSTR version = const_cast<BSTR>(L"15.0");
    BSTR authInfo = nullptr;

    HRESULT hr = obj.GetAuthenticationInfo(version, &authInfo);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(authInfo, nullptr);

    std::wstring result(authInfo);
    EXPECT_NE(result.find(L"<authenticationinfo>"), std::wstring::npos);
    EXPECT_NE(result.find(L"<version>15.0</version>"), std::wstring::npos);
    EXPECT_NE(result.find(L"</authenticationinfo>"), std::wstring::npos);

    FreeBSTR(authInfo);
}

TEST(CUCOfficeIntegrationTest, GetAuthenticationInfo_NullVersion) {
    CUCOfficeIntegration obj;
    BSTR authInfo = nullptr;

    HRESULT hr = obj.GetAuthenticationInfo(nullptr, &authInfo);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(authInfo, nullptr);

    std::wstring result(authInfo);
    EXPECT_NE(result.find(L"<version></version>"), std::wstring::npos);

    FreeBSTR(authInfo);
}

TEST(CUCOfficeIntegrationTest, GetAuthenticationInfo_NullOutput) {
    CUCOfficeIntegration obj;
    BSTR version = const_cast<BSTR>(L"15.0");
    HRESULT hr = obj.GetAuthenticationInfo(version, nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

// ── GetInterface ──────────────────────────────────────────────────────────

TEST(CUCOfficeIntegrationTest, GetInterface_ILyncClient) {
    CUCOfficeIntegration obj;
    IUnknown* pUnk = nullptr;

    HRESULT hr = obj.GetInterface(const_cast<BSTR>(L"ILyncClient"), &pUnk);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(pUnk, nullptr);

    // Verify it supports ILyncClient QI
    void* pLC = nullptr;
    hr = pUnk->QueryInterface(IID_ILyncClient, &pLC);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pLC, nullptr);
    if (pLC) static_cast<IUnknown*>(pLC)->Release();

    pUnk->Release();
}

TEST(CUCOfficeIntegrationTest, GetInterface_IAutomation) {
    CUCOfficeIntegration obj;
    IUnknown* pUnk = nullptr;

    HRESULT hr = obj.GetInterface(const_cast<BSTR>(L"IAutomation"), &pUnk);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(pUnk, nullptr);

    // Verify it supports IAutomation QI
    void* pAuto = nullptr;
    hr = pUnk->QueryInterface(IID_IAutomation, &pAuto);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pAuto, nullptr);
    if (pAuto) static_cast<IUnknown*>(pAuto)->Release();

    pUnk->Release();
}

TEST(CUCOfficeIntegrationTest, GetInterface_Singleton) {
    CUCOfficeIntegration obj;
    IUnknown* p1 = nullptr;
    IUnknown* p2 = nullptr;

    obj.GetInterface(const_cast<BSTR>(L"ILyncClient"), &p1);
    obj.GetInterface(const_cast<BSTR>(L"ILyncClient"), &p2);

    // Same lazy-created singleton — same underlying object
    EXPECT_EQ(p1, p2);

    if (p1) p1->Release();
    if (p2) p2->Release();
}

TEST(CUCOfficeIntegrationTest, GetInterface_UnknownName) {
    CUCOfficeIntegration obj;
    IUnknown* pUnk = nullptr;

    HRESULT hr = obj.GetInterface(const_cast<BSTR>(L"IBogus"), &pUnk);
    EXPECT_EQ(hr, E_NOINTERFACE);
    EXPECT_EQ(pUnk, nullptr);
}

TEST(CUCOfficeIntegrationTest, GetInterface_NullName) {
    CUCOfficeIntegration obj;
    IUnknown* pUnk = nullptr;

    HRESULT hr = obj.GetInterface(nullptr, &pUnk);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST(CUCOfficeIntegrationTest, GetInterface_NullOutput) {
    CUCOfficeIntegration obj;
    HRESULT hr = obj.GetInterface(const_cast<BSTR>(L"ILyncClient"), nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

// ── GetSupportedFeatures ──────────────────────────────────────────────────

TEST(CUCOfficeIntegrationTest, GetSupportedFeatures_IncludesPresence) {
    CUCOfficeIntegration obj;
    OIFeature features = oiFeatureNone;

    HRESULT hr = obj.GetSupportedFeatures(&features);
    EXPECT_EQ(hr, S_OK);
    EXPECT_TRUE(features & oiFeaturePresence);
}

TEST(CUCOfficeIntegrationTest, GetSupportedFeatures_NullOutput) {
    CUCOfficeIntegration obj;
    HRESULT hr = obj.GetSupportedFeatures(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

// ── Event sinks (_IUCOfficeIntegrationEvents) ─────────────────────────────

// Simple mock sink for testing
class MockIntegrationEventSink : public _IUCOfficeIntegrationEvents {
public:
    int shutdownCount = 0;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (ppv) *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }

    HRESULT STDMETHODCALLTYPE OnShuttingDown() override {
        ++shutdownCount;
        return S_OK;
    }
};

TEST(CUCOfficeIntegrationTest, FireOnShuttingDown_NotifiesSinks) {
    CUCOfficeIntegration obj;
    MockIntegrationEventSink sink1, sink2;

    obj.AddSink(&sink1);
    obj.AddSink(&sink2);
    obj.FireOnShuttingDown();

    EXPECT_EQ(sink1.shutdownCount, 1);
    EXPECT_EQ(sink2.shutdownCount, 1);
}

TEST(CUCOfficeIntegrationTest, RemoveSink_StopsNotification) {
    CUCOfficeIntegration obj;
    MockIntegrationEventSink sink;

    obj.AddSink(&sink);
    obj.FireOnShuttingDown();
    EXPECT_EQ(sink.shutdownCount, 1);

    obj.RemoveSink(&sink);
    obj.FireOnShuttingDown();
    EXPECT_EQ(sink.shutdownCount, 1); // Not incremented
}

TEST(CUCOfficeIntegrationTest, AddSink_NullIgnored) {
    CUCOfficeIntegration obj;
    obj.AddSink(nullptr); // Should not crash
    obj.FireOnShuttingDown(); // Should not crash
}
