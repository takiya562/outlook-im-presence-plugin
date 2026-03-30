// Unit tests for CAutomation — IAutomation COM class.
// Validates: Requirements 8.1, 8.2, 8.3

#include <gtest/gtest.h>
#include <gmock/gmock.h>
#include "automation.h"
#include "presence_provider_factory.h"
#include "mock_presence_provider.h"

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;
using ::testing::Return;
using ::testing::_;

class AutomationTest : public ::testing::Test {
protected:
    void SetUp() override {
        mockProvider_ = std::make_shared<MockPresenceProvider>();
        PresenceProviderFactory::Instance().SetProvider(mockProvider_);
        automation_ = new CAutomation();
    }

    void TearDown() override {
        if (automation_) {
            automation_->Release();
            automation_ = nullptr;
        }
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }

    std::shared_ptr<MockPresenceProvider> mockProvider_;
    CAutomation* automation_ = nullptr;
};

// ── IUnknown tests ────────────────────────────────────────────────────────

TEST_F(AutomationTest, QueryInterface_IUnknown_Succeeds) {
    IUnknown* pUnk = nullptr;
    HRESULT hr = automation_->QueryInterface(IID_IUnknown, reinterpret_cast<void**>(&pUnk));
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pUnk, nullptr);
    if (pUnk) pUnk->Release();
}

TEST_F(AutomationTest, QueryInterface_IAutomation_Succeeds) {
    IAutomation* pAuto = nullptr;
    HRESULT hr = automation_->QueryInterface(IID_IAutomation, reinterpret_cast<void**>(&pAuto));
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(pAuto, nullptr);
    if (pAuto) pAuto->Release();
}

TEST_F(AutomationTest, QueryInterface_UnsupportedIID_ReturnsNoInterface) {
    void* pObj = nullptr;
    HRESULT hr = automation_->QueryInterface(IID_ILyncClient, &pObj);
    EXPECT_EQ(hr, E_NOINTERFACE);
    EXPECT_EQ(pObj, nullptr);
}

TEST_F(AutomationTest, QueryInterface_NullOutput_ReturnsInvalidArg) {
    HRESULT hr = automation_->QueryInterface(IID_IUnknown, nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
}

TEST_F(AutomationTest, AddRef_Release_RefCounting) {
    ULONG ref1 = automation_->AddRef();
    EXPECT_GE(ref1, 2u);
    ULONG ref2 = automation_->Release();
    EXPECT_EQ(ref2, ref1 - 1);
}

// ── StartConversation tests (via simplified helper) ───────────────────────

TEST_F(AutomationTest, StartConversationSimple_Connected_ReturnsSOK) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(true));
    ON_CALL(*mockProvider_, StartConversation(_, _)).WillByDefault(Return(true));

    std::vector<std::wstring> uris = {L"sip:user@example.com"};
    HRESULT hr = automation_->StartConversationSimple(1, uris);
    EXPECT_EQ(hr, S_OK);
}

TEST_F(AutomationTest, StartConversationSimple_NotConnected_ReturnsEFail) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(false));

    std::vector<std::wstring> uris = {L"sip:user@example.com"};
    HRESULT hr = automation_->StartConversationSimple(1, uris);
    EXPECT_EQ(hr, E_FAIL);
}

TEST_F(AutomationTest, StartConversationSimple_ForwardsModalityAndUris) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(true));

    std::vector<std::wstring> uris = {L"sip:alice@example.com", L"sip:bob@example.com"};
    int modality = 3;

    EXPECT_CALL(*mockProvider_, StartConversation(modality, uris))
        .Times(1)
        .WillOnce(Return(true));

    HRESULT hr = automation_->StartConversationSimple(modality, uris);
    EXPECT_EQ(hr, S_OK);
}

TEST_F(AutomationTest, StartConversationSimple_EmptyUris_Connected_ReturnsSOK) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(true));
    ON_CALL(*mockProvider_, StartConversation(_, _)).WillByDefault(Return(true));

    std::vector<std::wstring> uris;
    HRESULT hr = automation_->StartConversationSimple(0, uris);
    EXPECT_EQ(hr, S_OK);
}

// ── StartConversation COM method (SAFEARRAY path) ─────────────────────────

TEST_F(AutomationTest, StartConversation_NullAsyncResult_Connected_ReturnsSOK) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(true));
    ON_CALL(*mockProvider_, StartConversation(_, _)).WillByDefault(Return(true));

    VARIANT ctx;
    std::memset(&ctx, 0, sizeof(ctx));
    HRESULT hr = automation_->StartConversation(1, nullptr, ctx, nullptr);
    EXPECT_EQ(hr, S_OK);
}

TEST_F(AutomationTest, StartConversation_SetsAsyncResultToNull) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(true));
    ON_CALL(*mockProvider_, StartConversation(_, _)).WillByDefault(Return(true));

    VARIANT ctx;
    std::memset(&ctx, 0, sizeof(ctx));
    IUnknown* asyncResult = reinterpret_cast<IUnknown*>(0xDEAD);
    HRESULT hr = automation_->StartConversation(1, nullptr, ctx, &asyncResult);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(asyncResult, nullptr);
}

TEST_F(AutomationTest, StartConversation_NotConnected_ReturnsEFail) {
    ON_CALL(*mockProvider_, IsConnected()).WillByDefault(Return(false));

    VARIANT ctx;
    std::memset(&ctx, 0, sizeof(ctx));
    IUnknown* asyncResult = nullptr;
    HRESULT hr = automation_->StartConversation(1, nullptr, ctx, &asyncResult);
    EXPECT_EQ(hr, E_FAIL);
}
