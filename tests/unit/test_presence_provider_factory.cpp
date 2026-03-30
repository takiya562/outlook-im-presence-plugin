// Unit tests for PresenceProviderFactory singleton
// Validates: Requirements 6.1

#include <gtest/gtest.h>
#include "presence_provider_factory.h"

using namespace OutlookIMPlugin;

// Helper: a trivial mock provider to verify injection
class MockProvider : public IIMPresenceProvider {
public:
    bool Connect() override { return false; }
    void Disconnect() override {}
    bool IsConnected() const override { return false; }
    PresenceData QueryPresence(const std::wstring&) override { return {}; }
    std::vector<PresenceData> BatchQueryPresence(const std::vector<std::wstring>&) override { return {}; }
    void Subscribe(const std::vector<std::wstring>&) override {}
    void Unsubscribe(const std::vector<std::wstring>&) override {}
    bool StartConversation(int, const std::vector<std::wstring>&) override { return true; }
    std::vector<GroupData> QueryGroups() override { return {}; }
    void SetPresenceUpdateCallback(PresenceUpdateCallback) override {}
    void SetConnectionStateCallback(ConnectionStateCallback) override {}
};

class PresenceProviderFactoryTest : public ::testing::Test {
protected:
    void SetUp() override {
        // Reset to default (stub) before each test
        PresenceProviderFactory::Instance().SetProvider(nullptr);
    }
};

TEST_F(PresenceProviderFactoryTest, SingletonReturnsSameInstance) {
    auto& a = PresenceProviderFactory::Instance();
    auto& b = PresenceProviderFactory::Instance();
    EXPECT_EQ(&a, &b);
}

TEST_F(PresenceProviderFactoryTest, DefaultProviderIsStub) {
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    ASSERT_NE(provider, nullptr);
    // StubPresenceProvider::Connect() returns true
    EXPECT_TRUE(provider->Connect());
    // StubPresenceProvider::StartConversation() returns false
    EXPECT_FALSE(provider->StartConversation(0, {}));
}

TEST_F(PresenceProviderFactoryTest, SetProviderInjectsCustomImpl) {
    auto mock = std::make_shared<MockProvider>();
    PresenceProviderFactory::Instance().SetProvider(mock);

    auto provider = PresenceProviderFactory::Instance().GetProvider();
    EXPECT_EQ(provider, mock);
    // MockProvider::StartConversation returns true (unlike stub)
    EXPECT_TRUE(provider->StartConversation(0, {}));
}

TEST_F(PresenceProviderFactoryTest, SetProviderNullFallsBackToStub) {
    // First inject a custom provider
    auto mock = std::make_shared<MockProvider>();
    PresenceProviderFactory::Instance().SetProvider(mock);
    EXPECT_EQ(PresenceProviderFactory::Instance().GetProvider(), mock);

    // Reset to nullptr — next GetProvider should create a stub
    PresenceProviderFactory::Instance().SetProvider(nullptr);
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    ASSERT_NE(provider, nullptr);
    EXPECT_NE(provider, mock);
    // Verify it behaves like StubPresenceProvider
    EXPECT_TRUE(provider->Connect());
    EXPECT_FALSE(provider->StartConversation(0, {}));
}
