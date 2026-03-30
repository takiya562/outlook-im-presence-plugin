// Unit tests for CContactManager — IContactManager COM class.
// Validates: Requirements 3.4, 4.1, 5.1, 5.4, 6.5

#include <gtest/gtest.h>
#include <gmock/gmock.h>
#include "contact_manager.h"
#include "presence_provider_factory.h"
#include "mock_presence_provider.h"

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;

// ── Helper: free a BSTR allocated by non-Windows stub ─────────────────────
static void FreeBSTR(BSTR bstr) {
#ifdef _WIN32
    ::SysFreeString(bstr);
#else
    delete[] bstr;
#endif
}

// ── IUnknown tests ────────────────────────────────────────────────────────

TEST(CContactManagerTest, QueryInterfaceIUnknown) {
    auto* mgr = new CContactManager();
    void* pv = nullptr;
    HRESULT hr = mgr->QueryInterface(IID_IUnknown, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
    mgr->Release();
}

TEST(CContactManagerTest, QueryInterfaceIContactManager) {
    auto* mgr = new CContactManager();
    void* pv = nullptr;
    HRESULT hr = mgr->QueryInterface(IID_IContactManager, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
    mgr->Release();
}

TEST(CContactManagerTest, QueryInterfaceUnsupported) {
    auto* mgr = new CContactManager();
    void* pv = nullptr;
    HRESULT hr = mgr->QueryInterface(IID_IContact, &pv);
    EXPECT_EQ(hr, E_NOINTERFACE);
    EXPECT_EQ(pv, nullptr);
    mgr->Release();
}

TEST(CContactManagerTest, QueryInterfaceNullPointer) {
    auto* mgr = new CContactManager();
    HRESULT hr = mgr->QueryInterface(IID_IUnknown, nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    mgr->Release();
}

TEST(CContactManagerTest, AddRefRelease) {
    auto* mgr = new CContactManager();
    ULONG ref1 = mgr->AddRef();  // 2
    EXPECT_EQ(ref1, 2u);
    ULONG ref2 = mgr->AddRef();  // 3
    EXPECT_EQ(ref2, 3u);
    mgr->Release();  // 2
    mgr->Release();  // 1
    mgr->Release();  // 0 -> deleted
}

// ── GetContactByUri tests ─────────────────────────────────────────────────

TEST(CContactManagerTest, GetContactByUriReturnsValidContact) {
    auto* mgr = new CContactManager();
    std::wstring uri = L"sip:user@example.com";
    IContact* contact = nullptr;
    HRESULT hr = mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &contact);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(contact, nullptr);

    // Verify the URI matches
    BSTR bstrUri = nullptr;
    hr = contact->get_Uri(&bstrUri);
    EXPECT_EQ(hr, S_OK);
    EXPECT_STREQ(bstrUri, uri.c_str());
    FreeBSTR(bstrUri);

    contact->Release();
    mgr->Release();
}

TEST(CContactManagerTest, GetContactByUriCachesContact) {
    auto* mgr = new CContactManager();
    std::wstring uri = L"sip:cached@example.com";

    IContact* c1 = nullptr;
    IContact* c2 = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &c1);
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &c2);

    // Same object should be returned
    EXPECT_EQ(c1, c2);
    EXPECT_EQ(mgr->GetCachedContactCount(), 1u);

    c1->Release();
    c2->Release();
    mgr->Release();
}

TEST(CContactManagerTest, GetContactByUriDifferentUrisCreateDifferentContacts) {
    auto* mgr = new CContactManager();
    std::wstring uri1 = L"sip:alice@example.com";
    std::wstring uri2 = L"sip:bob@example.com";

    IContact* c1 = nullptr;
    IContact* c2 = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri1.c_str()), &c1);
    mgr->GetContactByUri(const_cast<wchar_t*>(uri2.c_str()), &c2);

    EXPECT_NE(c1, c2);
    EXPECT_EQ(mgr->GetCachedContactCount(), 2u);

    c1->Release();
    c2->Release();
    mgr->Release();
}

TEST(CContactManagerTest, GetContactByUriNullUri) {
    auto* mgr = new CContactManager();
    IContact* contact = nullptr;
    HRESULT hr = mgr->GetContactByUri(nullptr, &contact);
    EXPECT_EQ(hr, E_INVALIDARG);
    mgr->Release();
}

TEST(CContactManagerTest, GetContactByUriNullOutput) {
    auto* mgr = new CContactManager();
    std::wstring uri = L"sip:test@example.com";
    HRESULT hr = mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    mgr->Release();
}

// ── CreateSubscription tests ──────────────────────────────────────────────

TEST(CContactManagerTest, CreateSubscriptionReturnsValidObject) {
    auto* mgr = new CContactManager();
    IContactSubscription* sub = nullptr;
    HRESULT hr = mgr->CreateSubscription(&sub);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(sub, nullptr);
    if (sub) sub->Release();
    mgr->Release();
}

TEST(CContactManagerTest, CreateSubscriptionNullOutput) {
    auto* mgr = new CContactManager();
    HRESULT hr = mgr->CreateSubscription(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    mgr->Release();
}

TEST(CContactManagerTest, CreateSubscriptionReturnsUniqueObjects) {
    auto* mgr = new CContactManager();
    IContactSubscription* s1 = nullptr;
    IContactSubscription* s2 = nullptr;
    mgr->CreateSubscription(&s1);
    mgr->CreateSubscription(&s2);
    EXPECT_NE(s1, s2);
    if (s1) s1->Release();
    if (s2) s2->Release();
    mgr->Release();
}

// ── Lookup tests ──────────────────────────────────────────────────────────

TEST(CContactManagerTest, LookupDelegatesToGetContactByUri) {
    auto* mgr = new CContactManager();
    std::wstring uri = L"sip:lookup@example.com";

    IContact* c1 = nullptr;
    IContact* c2 = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &c1);
    mgr->Lookup(const_cast<wchar_t*>(uri.c_str()), &c2);

    // Should return the same cached object
    EXPECT_EQ(c1, c2);

    c1->Release();
    c2->Release();
    mgr->Release();
}

// ── get_Groups tests ──────────────────────────────────────────────────────

TEST(CContactManagerTest, GetGroupsReturnsValidCollection) {
    auto* mgr = new CContactManager();
    IGroupCollection* groups = nullptr;
    HRESULT hr = mgr->get_Groups(&groups);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(groups, nullptr);
    if (groups) {
        int count = -1;
        EXPECT_EQ(groups->get_Count(&count), S_OK);
        EXPECT_GE(count, 0);
        groups->Release();
    }
    mgr->Release();
}

TEST(CContactManagerTest, GetGroupsNullOutput) {
    auto* mgr = new CContactManager();
    HRESULT hr = mgr->get_Groups(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    mgr->Release();
}

// ── GetCachedContactCount tests ───────────────────────────────────────────

TEST(CContactManagerTest, InitialCacheIsEmpty) {
    auto* mgr = new CContactManager();
    EXPECT_EQ(mgr->GetCachedContactCount(), 0u);
    mgr->Release();
}

// ── Presence callback tests (Task 10.2) ───────────────────────────────────
// Validates: Requirements 5.4, 6.5

// Simple event sink to track OnContactInformationChanged calls
class TestContactEventSink : public UCCollaborationLib::_IContactEvents {
public:
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (!ppv) return E_INVALIDARG;
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }

    HRESULT STDMETHODCALLTYPE OnContactInformationChanged(
        UCCollaborationLib::IContact* contact,
        UCCollaborationLib::ContactInformationType* changedTypes,
        int typeCount) override
    {
        callCount++;
        lastContact = contact;
        lastTypeCount = typeCount;
        if (changedTypes && typeCount > 0) {
            lastChangedTypes.assign(changedTypes, changedTypes + typeCount);
        }
        return S_OK;
    }

    int callCount = 0;
    UCCollaborationLib::IContact* lastContact = nullptr;
    int lastTypeCount = 0;
    std::vector<UCCollaborationLib::ContactInformationType> lastChangedTypes;
};

// Fixture that sets up a mock provider in the factory and cleans up after
class PresenceCallbackTest : public ::testing::Test {
protected:
    void SetUp() override {
        mockProvider = std::make_shared<MockPresenceProvider>();
        PresenceProviderFactory::Instance().SetProvider(mockProvider);
        mgr = new CContactManager();
    }

    void TearDown() override {
        mgr->Release();
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }

    std::shared_ptr<MockPresenceProvider> mockProvider;
    CContactManager* mgr = nullptr;
};

TEST_F(PresenceCallbackTest, RegisterPresenceCallbackSetsCallbackOnProvider) {
    // Expect SetPresenceUpdateCallback to be called once
    IIMPresenceProvider::PresenceUpdateCallback capturedCallback;
    EXPECT_CALL(*mockProvider, SetPresenceUpdateCallback(testing::_))
        .WillOnce(testing::SaveArg<0>(&capturedCallback));

    mgr->RegisterPresenceCallback();

    // The callback should have been set
    EXPECT_TRUE(capturedCallback != nullptr);
}

TEST_F(PresenceCallbackTest, OnPresenceUpdateUpdatesContactPresence) {
    // First create a contact in the cache
    std::wstring uri = L"sip:alice@example.com";
    IContact* contact = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &contact);
    ASSERT_NE(contact, nullptr);

    // Verify initial state is Offline
    auto* ccontact = static_cast<CContact*>(contact);
    PresenceData initial = ccontact->GetPresenceData();
    EXPECT_EQ(initial.availability, ContactAvailability::Offline);

    // Push a presence update
    PresenceData newData;
    newData.availability = ContactAvailability::Free;
    newData.activity = ContactActivity::Available;
    newData.displayName = L"Alice";
    newData.statusText = L"Online";

    mgr->OnPresenceUpdate(uri, newData);

    // Verify the contact's presence was updated
    PresenceData updated = ccontact->GetPresenceData();
    EXPECT_EQ(updated.availability, ContactAvailability::Free);
    EXPECT_EQ(updated.activity, ContactActivity::Available);
    EXPECT_EQ(updated.displayName, L"Alice");
    EXPECT_EQ(updated.statusText, L"Online");

    contact->Release();
}

TEST_F(PresenceCallbackTest, OnPresenceUpdateFiresContactInformationChanged) {
    // Create a contact and attach an event sink
    std::wstring uri = L"sip:bob@example.com";
    IContact* contact = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &contact);
    ASSERT_NE(contact, nullptr);

    auto* ccontact = static_cast<CContact*>(contact);
    TestContactEventSink sink;
    ccontact->AddSink(&sink);

    // Push a presence update
    PresenceData newData;
    newData.availability = ContactAvailability::Busy;
    newData.activity = ContactActivity::InAMeeting;

    mgr->OnPresenceUpdate(uri, newData);

    // Verify the event was fired
    EXPECT_EQ(sink.callCount, 1);
    EXPECT_EQ(sink.lastContact, contact);
    EXPECT_EQ(sink.lastTypeCount, 5);
    // Should include all five changed types
    ASSERT_EQ(sink.lastChangedTypes.size(), 5u);

    ccontact->RemoveSink(&sink);
    contact->Release();
}

TEST_F(PresenceCallbackTest, OnPresenceUpdateIgnoresUnknownContact) {
    // Push an update for a contact not in the cache — should not crash
    PresenceData data;
    data.availability = ContactAvailability::Free;

    // This should be a no-op (no contact in cache)
    mgr->OnPresenceUpdate(L"sip:unknown@example.com", data);

    EXPECT_EQ(mgr->GetCachedContactCount(), 0u);
}

TEST_F(PresenceCallbackTest, RegisterAndFireCallbackEndToEnd) {
    // Capture the callback registered with the mock provider
    IIMPresenceProvider::PresenceUpdateCallback capturedCallback;
    EXPECT_CALL(*mockProvider, SetPresenceUpdateCallback(testing::_))
        .WillOnce(testing::SaveArg<0>(&capturedCallback));

    mgr->RegisterPresenceCallback();
    ASSERT_TRUE(capturedCallback != nullptr);

    // Create a contact in the cache
    std::wstring uri = L"sip:charlie@example.com";
    IContact* contact = nullptr;
    mgr->GetContactByUri(const_cast<wchar_t*>(uri.c_str()), &contact);
    ASSERT_NE(contact, nullptr);

    auto* ccontact = static_cast<CContact*>(contact);
    TestContactEventSink sink;
    ccontact->AddSink(&sink);

    // Simulate the provider firing the callback
    PresenceData newData;
    newData.availability = ContactAvailability::DoNotDisturb;
    newData.activity = ContactActivity::Presenting;
    newData.displayName = L"Charlie";

    capturedCallback(uri, newData);

    // Verify the full chain: callback → cache update → event fired
    PresenceData updated = ccontact->GetPresenceData();
    EXPECT_EQ(updated.availability, ContactAvailability::DoNotDisturb);
    EXPECT_EQ(updated.activity, ContactActivity::Presenting);
    EXPECT_EQ(updated.displayName, L"Charlie");
    EXPECT_EQ(sink.callCount, 1);

    ccontact->RemoveSink(&sink);
    contact->Release();
}
