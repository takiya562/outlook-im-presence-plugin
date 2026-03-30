// Integration tests for the Outlook IM Presence Plugin.
// Exercises the full end-to-end flow: Office → CUCOfficeIntegration →
// CLyncClient → CContactManager → CContact → IIMPresenceProvider.
// Validates: Requirements 4.5, 5.4, 6.5

#include <gtest/gtest.h>
#include <gmock/gmock.h>

#include "uc_office_integration.h"
#include "lync_client.h"
#include "contact_manager.h"
#include "contact.h"
#include "contact_subscription.h"
#include "presence_provider_factory.h"
#include "mock_presence_provider.h"

#include <chrono>
#include <string>
#include <vector>

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;
using ::testing::_;
using ::testing::SaveArg;
using ::testing::Return;

// ── Helpers ───────────────────────────────────────────────────────────────

static void FreeBSTR(BSTR bstr) {
#ifdef _WIN32
    ::SysFreeString(bstr);
#else
    delete[] bstr;
#endif
}

// Mock _ILyncClientEvents sink
class MockLyncEventSink : public _ILyncClientEvents {
public:
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (ppv) *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }
    MOCK_METHOD(HRESULT, OnStateChanged, (ClientState), (override));
};

// Simple _IContactEvents sink that records calls
class RecordingContactEventSink : public _IContactEvents {
public:
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (ppv) *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }

    HRESULT STDMETHODCALLTYPE OnContactInformationChanged(
        IContact* contact, ContactInformationType* changedTypes,
        int typeCount) override
    {
        callCount++;
        lastContact = contact;
        return S_OK;
    }

    int callCount = 0;
    IContact* lastContact = nullptr;
};

// ═══════════════════════════════════════════════════════════════════════════
// Test 1: Full forward flow
// Office → CUCOfficeIntegration → CLyncClient → CContactManager →
// CContact → IIMPresenceProvider
// ═══════════════════════════════════════════════════════════════════════════

class FullFlowIntegrationTest : public ::testing::Test {
protected:
    void SetUp() override {
        mockProvider_ = std::make_shared<MockPresenceProvider>();
        PresenceProviderFactory::Instance().SetProvider(mockProvider_);
    }
    void TearDown() override {
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }
    std::shared_ptr<MockPresenceProvider> mockProvider_;
};

TEST_F(FullFlowIntegrationTest, EndToEnd_PresenceQueryAndSubscription) {
    // Capture callbacks registered with the mock provider
    IIMPresenceProvider::ConnectionStateCallback connCallback;
    IIMPresenceProvider::PresenceUpdateCallback presCallback;
    EXPECT_CALL(*mockProvider_, SetConnectionStateCallback(_))
        .WillOnce(SaveArg<0>(&connCallback));
    EXPECT_CALL(*mockProvider_, SetPresenceUpdateCallback(_))
        .WillOnce(SaveArg<0>(&presCallback));
    EXPECT_CALL(*mockProvider_, Subscribe(_)).Times(1);

    // Step 1: Create CUCOfficeIntegration (entry point)
    auto* integration = new CUCOfficeIntegration();

    // Step 2: GetInterface("ILyncClient") → get CLyncClient
    IUnknown* pUnk = nullptr;
    std::wstring ifaceName = L"ILyncClient";
    HRESULT hr = integration->GetInterface(
        const_cast<wchar_t*>(ifaceName.c_str()), &pUnk);
    ASSERT_EQ(hr, S_OK);
    ASSERT_NE(pUnk, nullptr);

    // QI for ILyncClient
    void* pLync = nullptr;
    hr = pUnk->QueryInterface(IID_ILyncClient, &pLync);
    ASSERT_EQ(hr, S_OK);
    auto* lyncClient = static_cast<CLyncClient*>(pLync);

    // Step 3: Register connection callback, simulate connection
    MockLyncEventSink lyncSink;
    lyncClient->AddSink(&lyncSink);
    lyncClient->RegisterConnectionCallback();

    EXPECT_CALL(lyncSink, OnStateChanged(ClientState::SignedIn))
        .WillOnce(Return(S_OK));

    ASSERT_TRUE(connCallback);
    connCallback(true);  // simulate connected

    // Step 4: Verify State = SignedIn
    ClientState state;
    lyncClient->get_State(&state);
    EXPECT_EQ(state, ClientState::SignedIn);

    // Step 5: Get ContactManager
    IContactManager* pCM = nullptr;
    hr = lyncClient->get_ContactManager(&pCM);
    ASSERT_EQ(hr, S_OK);
    ASSERT_NE(pCM, nullptr);
    auto* contactMgr = static_cast<CContactManager*>(pCM);

    // Register presence callback on the contact manager
    contactMgr->RegisterPresenceCallback();

    // Step 6: GetContactByUri for multiple contacts
    std::vector<std::wstring> uris = {
        L"sip:alice@example.com",
        L"sip:bob@example.com",
        L"sip:charlie@example.com"
    };

    std::vector<IContact*> contacts;
    for (auto& uri : uris) {
        IContact* c = nullptr;
        hr = pCM->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &c);
        ASSERT_EQ(hr, S_OK);
        ASSERT_NE(c, nullptr);
        contacts.push_back(c);
    }

    // Step 7: Create subscription, add contacts, subscribe
    IContactSubscription* pSub = nullptr;
    hr = pCM->CreateSubscription(&pSub);
    ASSERT_EQ(hr, S_OK);
    ASSERT_NE(pSub, nullptr);

    for (auto* c : contacts) {
        hr = pSub->AddContact(c);
        EXPECT_EQ(hr, S_OK);
    }

    hr = pSub->Subscribe(ContactSubscriptionRefreshRate::High);
    EXPECT_EQ(hr, S_OK);

    // Step 8: Attach event sinks to contacts and simulate presence updates
    std::vector<RecordingContactEventSink> sinks(uris.size());
    for (size_t i = 0; i < contacts.size(); ++i) {
        auto* cc = static_cast<CContact*>(contacts[i]);
        cc->AddSink(&sinks[i]);
    }

    // Simulate presence updates via the captured callback
    ASSERT_TRUE(presCallback);
    PresenceData pd;
    pd.availability = ContactAvailability::Free;
    pd.activity = ContactActivity::Available;
    pd.displayName = L"Alice";
    presCallback(uris[0], pd);

    pd.availability = ContactAvailability::Busy;
    pd.activity = ContactActivity::InAMeeting;
    pd.displayName = L"Bob";
    presCallback(uris[1], pd);

    pd.availability = ContactAvailability::DoNotDisturb;
    pd.activity = ContactActivity::Presenting;
    pd.displayName = L"Charlie";
    presCallback(uris[2], pd);

    // Step 9: Verify contacts have updated presence data
    for (size_t i = 0; i < contacts.size(); ++i) {
        EXPECT_EQ(sinks[i].callCount, 1)
            << "Sink " << i << " should have been notified once";
    }

    // Verify Alice's presence
    auto* alice = static_cast<CContact*>(contacts[0]);
    PresenceData aliceData = alice->GetPresenceData();
    EXPECT_EQ(aliceData.availability, ContactAvailability::Free);
    EXPECT_EQ(aliceData.displayName, L"Alice");

    // Verify Bob's presence
    auto* bob = static_cast<CContact*>(contacts[1]);
    PresenceData bobData = bob->GetPresenceData();
    EXPECT_EQ(bobData.availability, ContactAvailability::Busy);
    EXPECT_EQ(bobData.activity, ContactActivity::InAMeeting);

    // Verify Charlie's presence
    auto* charlie = static_cast<CContact*>(contacts[2]);
    PresenceData charlieData = charlie->GetPresenceData();
    EXPECT_EQ(charlieData.availability, ContactAvailability::DoNotDisturb);

    // Cleanup
    for (size_t i = 0; i < contacts.size(); ++i) {
        static_cast<CContact*>(contacts[i])->RemoveSink(&sinks[i]);
        contacts[i]->Release();
    }
    lyncClient->RemoveSink(&lyncSink);
    pSub->Release();
    pCM->Release();
    static_cast<IUnknown*>(pLync)->Release();
    pUnk->Release();
    integration->Release();
}

// ═══════════════════════════════════════════════════════════════════════════
// Test 2: Reverse flow
// IM Client → PresenceUpdateCallback → CContact →
// OnContactInformationChanged → Office (event sink)
// ═══════════════════════════════════════════════════════════════════════════

class ReverseFlowIntegrationTest : public ::testing::Test {
protected:
    void SetUp() override {
        mockProvider_ = std::make_shared<MockPresenceProvider>();
        PresenceProviderFactory::Instance().SetProvider(mockProvider_);
    }
    void TearDown() override {
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }
    std::shared_ptr<MockPresenceProvider> mockProvider_;
};

TEST_F(ReverseFlowIntegrationTest, PresenceUpdate_PropagatesThrough_ContactManager_To_EventSink) {
    // Capture the PresenceUpdateCallback
    IIMPresenceProvider::PresenceUpdateCallback capturedCallback;
    EXPECT_CALL(*mockProvider_, SetPresenceUpdateCallback(_))
        .WillOnce(SaveArg<0>(&capturedCallback));

    // Set up ContactManager and register callback
    auto* mgr = new CContactManager();
    mgr->RegisterPresenceCallback();
    ASSERT_TRUE(capturedCallback);

    // Create contacts in the cache
    std::wstring uri1 = L"sip:dave@example.com";
    std::wstring uri2 = L"sip:eve@example.com";

    IContact* c1 = nullptr;
    IContact* c2 = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri1.c_str()), &c1);
    mgr->GetContactByUri(const_cast<wchar_t*>(uri2.c_str()), &c2);
    ASSERT_NE(c1, nullptr);
    ASSERT_NE(c2, nullptr);

    // Attach event sinks
    RecordingContactEventSink sink1, sink2;
    static_cast<CContact*>(c1)->AddSink(&sink1);
    static_cast<CContact*>(c2)->AddSink(&sink2);

    // Fire presence updates through the captured callback (simulating IM client push)
    PresenceData pd1;
    pd1.availability = ContactAvailability::Away;
    pd1.activity = ContactActivity::Away;
    pd1.displayName = L"Dave";
    pd1.statusText = L"Be right back";
    capturedCallback(uri1, pd1);

    PresenceData pd2;
    pd2.availability = ContactAvailability::Free;
    pd2.activity = ContactActivity::Available;
    pd2.displayName = L"Eve";
    pd2.statusText = L"Online";
    capturedCallback(uri2, pd2);

    // Verify event sinks received notifications
    EXPECT_EQ(sink1.callCount, 1);
    EXPECT_EQ(sink1.lastContact, c1);
    EXPECT_EQ(sink2.callCount, 1);
    EXPECT_EQ(sink2.lastContact, c2);

    // Verify contact data is updated
    PresenceData d1 = static_cast<CContact*>(c1)->GetPresenceData();
    EXPECT_EQ(d1.availability, ContactAvailability::Away);
    EXPECT_EQ(d1.statusText, L"Be right back");

    PresenceData d2 = static_cast<CContact*>(c2)->GetPresenceData();
    EXPECT_EQ(d2.availability, ContactAvailability::Free);
    EXPECT_EQ(d2.displayName, L"Eve");

    // Verify via GetContactInformation COM interface
    VARIANT v{};
    HRESULT hr = c1->GetContactInformation(ContactInformationType::Availability, &v);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(v.vt, VT_I4);
    EXPECT_EQ(v.lVal, static_cast<long>(static_cast<int>(ContactAvailability::Away)));

    hr = c2->GetContactInformation(ContactInformationType::Availability, &v);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(v.lVal, static_cast<long>(static_cast<int>(ContactAvailability::Free)));

    // Cleanup
    static_cast<CContact*>(c1)->RemoveSink(&sink1);
    static_cast<CContact*>(c2)->RemoveSink(&sink2);
    c1->Release();
    c2->Release();
    mgr->Release();
}

TEST_F(ReverseFlowIntegrationTest, MultipleUpdates_SameContact_AllPropagated) {
    IIMPresenceProvider::PresenceUpdateCallback capturedCallback;
    EXPECT_CALL(*mockProvider_, SetPresenceUpdateCallback(_))
        .WillOnce(SaveArg<0>(&capturedCallback));

    auto* mgr = new CContactManager();
    mgr->RegisterPresenceCallback();
    ASSERT_TRUE(capturedCallback);

    std::wstring uri = L"sip:frank@example.com";
    IContact* contact = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &contact);
    ASSERT_NE(contact, nullptr);

    RecordingContactEventSink sink;
    static_cast<CContact*>(contact)->AddSink(&sink);

    // Fire 3 sequential updates
    PresenceData pd;
    pd.availability = ContactAvailability::Free;
    capturedCallback(uri, pd);

    pd.availability = ContactAvailability::Busy;
    capturedCallback(uri, pd);

    pd.availability = ContactAvailability::DoNotDisturb;
    capturedCallback(uri, pd);

    // All 3 updates should have fired events
    EXPECT_EQ(sink.callCount, 3);

    // Final state should be DoNotDisturb
    PresenceData final_data = static_cast<CContact*>(contact)->GetPresenceData();
    EXPECT_EQ(final_data.availability, ContactAvailability::DoNotDisturb);

    static_cast<CContact*>(contact)->RemoveSink(&sink);
    contact->Release();
    mgr->Release();
}

// ═══════════════════════════════════════════════════════════════════════════
// Test 3: Performance — query 100 contacts in < 500ms
// Validates: Requirement 4.5
// ═══════════════════════════════════════════════════════════════════════════

class PerformanceIntegrationTest : public ::testing::Test {
protected:
    void SetUp() override {
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }
    void TearDown() override {
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }
};

TEST_F(PerformanceIntegrationTest, Query100Contacts_Under500ms) {
    auto* mgr = new CContactManager();

    auto start = std::chrono::steady_clock::now();

    // Create 100 contacts via GetContactByUri
    std::vector<IContact*> contacts;
    contacts.reserve(100);
    for (int i = 0; i < 100; ++i) {
        std::wstring uri = L"sip:user" + std::to_wstring(i) + L"@example.com";
        IContact* c = nullptr;
        HRESULT hr = mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &c);
        ASSERT_EQ(hr, S_OK);
        ASSERT_NE(c, nullptr);
        contacts.push_back(c);
    }

    auto end = std::chrono::steady_clock::now();
    auto elapsed = std::chrono::duration_cast<std::chrono::milliseconds>(end - start);

    // Assert total time < 500ms
    EXPECT_LT(elapsed.count(), 500)
        << "Querying 100 contacts took " << elapsed.count()
        << "ms, which exceeds the 500ms threshold";

    // Verify all 100 contacts are cached
    EXPECT_EQ(mgr->GetCachedContactCount(), 100u);

    // Verify each contact has the correct URI
    for (int i = 0; i < 100; ++i) {
        BSTR uri = nullptr;
        contacts[i]->get_Uri(&uri);
        std::wstring expected = L"sip:user" + std::to_wstring(i) + L"@example.com";
        EXPECT_STREQ(uri, expected.c_str());
        FreeBSTR(uri);
    }

    // Cleanup
    for (auto* c : contacts) {
        c->Release();
    }
    mgr->Release();
}
