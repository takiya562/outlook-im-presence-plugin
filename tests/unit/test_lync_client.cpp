// Unit tests for CLyncClient and CSelf.
// Validates: Requirements 3.1, 3.2, 3.3, 3.4, 3.5, 6.2, 6.3

#include <gtest/gtest.h>
#include <gmock/gmock.h>

#include "lync_client.h"
#include "mock_presence_provider.h"
#include "presence_provider_factory.h"

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;

// ── Helper: mock _ILyncClientEvents sink ──────────────────────────────────

class MockLyncClientEventsSink : public _ILyncClientEvents {
public:
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (ppv) *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }

    MOCK_METHOD(HRESULT, OnStateChanged, (ClientState newState), (override));
};

// ── Helper: free BSTR allocated by non-Windows stub ───────────────────────

static void FreeBSTR(BSTR bstr) {
#ifdef _WIN32
    ::SysFreeString(bstr);
#else
    delete[] bstr;
#endif
}

// ═══════════════════════════════════════════════════════════════════════════
// CSelf tests
// ═══════════════════════════════════════════════════════════════════════════

class CSelfTest : public ::testing::Test {
protected:
    void TearDown() override {
        if (m_self) m_self->Release();
    }
    CSelf* m_self = nullptr;
};

TEST_F(CSelfTest, QueryInterface_ISelf_Succeeds) {
    m_self = new CSelf(L"sip:user@example.com");
    void* pv = nullptr;
    HRESULT hr = m_self->QueryInterface(IID_ISelf, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
}

TEST_F(CSelfTest, QueryInterface_IUnknown_Succeeds) {
    m_self = new CSelf(L"sip:user@example.com");
    void* pv = nullptr;
    HRESULT hr = m_self->QueryInterface(IID_IUnknown, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
}

TEST_F(CSelfTest, QueryInterface_Unknown_IID_Returns_E_NOINTERFACE) {
    m_self = new CSelf(L"sip:user@example.com");
    void* pv = nullptr;
    GUID bogus = {0x12345678, 0, 0, {0}};
    HRESULT hr = m_self->QueryInterface(bogus, &pv);
    EXPECT_EQ(hr, E_NOINTERFACE);
    EXPECT_EQ(pv, nullptr);
}

TEST_F(CSelfTest, get_Uri_Returns_SipUri) {
    m_self = new CSelf(L"sip:alice@contoso.com");
    BSTR uri = nullptr;
    HRESULT hr = m_self->get_Uri(&uri);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(uri, nullptr);
    EXPECT_STREQ(uri, L"sip:alice@contoso.com");
    FreeBSTR(uri);
}

TEST_F(CSelfTest, get_Uri_NullPtr_Returns_E_INVALIDARG) {
    m_self = new CSelf(L"sip:user@example.com");
    HRESULT hr = m_self->get_Uri(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST_F(CSelfTest, GetContactInformation_NoContact_Returns_Defaults) {
    m_self = new CSelf(L"sip:user@example.com");
    VARIANT v{};
    HRESULT hr = m_self->GetContactInformation(ContactInformationType::Availability, &v);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(v.vt, VT_I4);
    EXPECT_EQ(v.lVal, static_cast<long>(static_cast<int>(ContactAvailability::Offline)));
}

TEST_F(CSelfTest, GetContactInformation_WithContact_Delegates) {
    m_self = new CSelf(L"sip:user@example.com");
    CContact contact(L"sip:user@example.com");
    PresenceData pd;
    pd.availability = ContactAvailability::Free;
    pd.activity = ContactActivity::Available;
    contact.UpdatePresence(pd);

    m_self->SetContact(&contact);

    VARIANT v{};
    HRESULT hr = m_self->GetContactInformation(ContactInformationType::Availability, &v);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(v.vt, VT_I4);
    EXPECT_EQ(v.lVal, static_cast<long>(static_cast<int>(ContactAvailability::Free)));
}

TEST_F(CSelfTest, GetContactInformation_NullValue_Returns_E_INVALIDARG) {
    m_self = new CSelf(L"sip:user@example.com");
    HRESULT hr = m_self->GetContactInformation(ContactInformationType::Availability, nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

// ═══════════════════════════════════════════════════════════════════════════
// CLyncClient tests
// ═══════════════════════════════════════════════════════════════════════════

class CLyncClientTest : public ::testing::Test {
protected:
    void SetUp() override {
        m_client = new CLyncClient();
    }
    void TearDown() override {
        // Reset the provider factory to avoid leaking mock state
        PresenceProviderFactory::Instance().SetProvider(nullptr);
        if (m_client) m_client->Release();
    }
    CLyncClient* m_client = nullptr;
};

TEST_F(CLyncClientTest, InitialState_Is_Initializing) {
    ClientState state;
    HRESULT hr = m_client->get_State(&state);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(state, ClientState::Initializing);
}

TEST_F(CLyncClientTest, get_State_NullPtr_Returns_E_INVALIDARG) {
    HRESULT hr = m_client->get_State(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST_F(CLyncClientTest, get_Self_Returns_ISelf) {
    m_client->SetUri(L"sip:me@example.com");
    ISelf* self = nullptr;
    HRESULT hr = m_client->get_Self(&self);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(self, nullptr);

    BSTR uri = nullptr;
    self->get_Uri(&uri);
    EXPECT_STREQ(uri, L"sip:me@example.com");
    FreeBSTR(uri);
    self->Release();
}

TEST_F(CLyncClientTest, get_Self_NullPtr_Returns_E_INVALIDARG) {
    HRESULT hr = m_client->get_Self(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST_F(CLyncClientTest, get_Self_Returns_Same_Instance) {
    ISelf* self1 = nullptr;
    ISelf* self2 = nullptr;
    m_client->get_Self(&self1);
    m_client->get_Self(&self2);
    EXPECT_EQ(self1, self2);
    if (self1) self1->Release();
    if (self2) self2->Release();
}

TEST_F(CLyncClientTest, get_ContactManager_Returns_IContactManager) {
    IContactManager* cm = nullptr;
    HRESULT hr = m_client->get_ContactManager(&cm);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(cm, nullptr);
    cm->Release();
}

TEST_F(CLyncClientTest, get_ContactManager_NullPtr_Returns_E_INVALIDARG) {
    HRESULT hr = m_client->get_ContactManager(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST_F(CLyncClientTest, get_ContactManager_Returns_Same_Instance) {
    IContactManager* cm1 = nullptr;
    IContactManager* cm2 = nullptr;
    m_client->get_ContactManager(&cm1);
    m_client->get_ContactManager(&cm2);
    EXPECT_EQ(cm1, cm2);
    if (cm1) cm1->Release();
    if (cm2) cm2->Release();
}

TEST_F(CLyncClientTest, get_Uri_Returns_SetUri) {
    m_client->SetUri(L"sip:bob@contoso.com");
    BSTR uri = nullptr;
    HRESULT hr = m_client->get_Uri(&uri);
    EXPECT_EQ(hr, S_OK);
    ASSERT_NE(uri, nullptr);
    EXPECT_STREQ(uri, L"sip:bob@contoso.com");
    FreeBSTR(uri);
}

TEST_F(CLyncClientTest, get_Uri_NullPtr_Returns_E_INVALIDARG) {
    HRESULT hr = m_client->get_Uri(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST_F(CLyncClientTest, QueryInterface_ILyncClient_Succeeds) {
    void* pv = nullptr;
    HRESULT hr = m_client->QueryInterface(IID_ILyncClient, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
}

TEST_F(CLyncClientTest, QueryInterface_IUnknown_Succeeds) {
    void* pv = nullptr;
    HRESULT hr = m_client->QueryInterface(IID_IUnknown, &pv);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pv, nullptr);
    if (pv) static_cast<IUnknown*>(pv)->Release();
}

TEST_F(CLyncClientTest, SetState_Changes_State) {
    m_client->SetState(ClientState::SignedIn);
    EXPECT_EQ(m_client->GetState(), ClientState::SignedIn);

    m_client->SetState(ClientState::SignedOut);
    EXPECT_EQ(m_client->GetState(), ClientState::SignedOut);
}

TEST_F(CLyncClientTest, SetState_Fires_OnStateChanged) {
    MockLyncClientEventsSink sink;
    m_client->AddSink(&sink);

    EXPECT_CALL(sink, OnStateChanged(ClientState::SignedIn))
        .Times(1)
        .WillOnce(::testing::Return(S_OK));

    m_client->SetState(ClientState::SignedIn);
}

TEST_F(CLyncClientTest, SetState_SameState_Does_Not_Fire_Event) {
    // State is already Initializing
    MockLyncClientEventsSink sink;
    m_client->AddSink(&sink);

    EXPECT_CALL(sink, OnStateChanged(::testing::_)).Times(0);

    m_client->SetState(ClientState::Initializing);
}

TEST_F(CLyncClientTest, RemoveSink_Stops_Events) {
    MockLyncClientEventsSink sink;
    m_client->AddSink(&sink);
    m_client->RemoveSink(&sink);

    EXPECT_CALL(sink, OnStateChanged(::testing::_)).Times(0);

    m_client->SetState(ClientState::SignedIn);
}

TEST_F(CLyncClientTest, MultipleSinks_All_Notified) {
    MockLyncClientEventsSink sink1, sink2;
    m_client->AddSink(&sink1);
    m_client->AddSink(&sink2);

    EXPECT_CALL(sink1, OnStateChanged(ClientState::SignedIn))
        .Times(1).WillOnce(::testing::Return(S_OK));
    EXPECT_CALL(sink2, OnStateChanged(ClientState::SignedIn))
        .Times(1).WillOnce(::testing::Return(S_OK));

    m_client->SetState(ClientState::SignedIn);
}

TEST_F(CLyncClientTest, RegisterConnectionCallback_Connected_Sets_SignedIn) {
    auto mockProvider = std::make_shared<MockPresenceProvider>();
    PresenceProviderFactory::Instance().SetProvider(mockProvider);

    IIMPresenceProvider::ConnectionStateCallback capturedCallback;
    EXPECT_CALL(*mockProvider, SetConnectionStateCallback(::testing::_))
        .WillOnce(::testing::SaveArg<0>(&capturedCallback));

    m_client->RegisterConnectionCallback();

    // Simulate connection
    ASSERT_TRUE(capturedCallback);
    capturedCallback(true);
    EXPECT_EQ(m_client->GetState(), ClientState::SignedIn);
}

TEST_F(CLyncClientTest, RegisterConnectionCallback_Disconnected_Sets_SignedOut) {
    auto mockProvider = std::make_shared<MockPresenceProvider>();
    PresenceProviderFactory::Instance().SetProvider(mockProvider);

    IIMPresenceProvider::ConnectionStateCallback capturedCallback;
    EXPECT_CALL(*mockProvider, SetConnectionStateCallback(::testing::_))
        .WillOnce(::testing::SaveArg<0>(&capturedCallback));

    m_client->RegisterConnectionCallback();

    // First connect, then disconnect
    capturedCallback(true);
    EXPECT_EQ(m_client->GetState(), ClientState::SignedIn);

    capturedCallback(false);
    EXPECT_EQ(m_client->GetState(), ClientState::SignedOut);
}

TEST_F(CLyncClientTest, ConnectionCallback_Fires_OnStateChanged_Event) {
    auto mockProvider = std::make_shared<MockPresenceProvider>();
    PresenceProviderFactory::Instance().SetProvider(mockProvider);

    IIMPresenceProvider::ConnectionStateCallback capturedCallback;
    EXPECT_CALL(*mockProvider, SetConnectionStateCallback(::testing::_))
        .WillOnce(::testing::SaveArg<0>(&capturedCallback));

    m_client->RegisterConnectionCallback();

    MockLyncClientEventsSink sink;
    m_client->AddSink(&sink);

    EXPECT_CALL(sink, OnStateChanged(ClientState::SignedIn))
        .Times(1).WillOnce(::testing::Return(S_OK));

    capturedCallback(true);
}
