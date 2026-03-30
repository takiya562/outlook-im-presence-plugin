// Unit tests for Registration functions.
// Tests verify the in-memory store is correctly updated by each function.
// On Windows, real registry operations also happen but are not verified here
// (would require admin privileges).
// Validates: Requirements 1.1, 1.2, 1.6

#include <gtest/gtest.h>
#include "registration.h"

using namespace OutlookIMPlugin::Registration;

class RegistrationTest : public ::testing::Test {
protected:
    void SetUp() override {
        detail::GetStore().Reset();
    }
    void TearDown() override {
        detail::GetStore().Reset();
    }
};

// ── RegisterIMProvider Tests ──────────────────────────────────────────────

TEST_F(RegistrationTest, RegisterIMProvider_WritesCorrectValues) {
    RegisterIMProvider();

    auto& store = detail::GetStore();
    EXPECT_TRUE(store.imProviderRegistered);
    EXPECT_EQ(store.imProviderValues[L"FriendlyName"],
              std::wstring(kFriendlyName));
    EXPECT_EQ(store.imProviderValues[L"ProcessName"],
              std::wstring(kProcessName));
    EXPECT_EQ(store.imProviderValues[L"GUID"],
              std::wstring(kCLSIDString));
}

TEST_F(RegistrationTest, RegisterIMProvider_FriendlyNameValue) {
    RegisterIMProvider();
    EXPECT_EQ(detail::GetStore().imProviderValues[L"FriendlyName"],
              std::wstring(L"Outlook IM Presence Plugin"));
}

TEST_F(RegistrationTest, RegisterIMProvider_ProcessNameValue) {
    RegisterIMProvider();
    EXPECT_EQ(detail::GetStore().imProviderValues[L"ProcessName"],
              std::wstring(L"OutlookIMPresencePlugin.exe"));
}

TEST_F(RegistrationTest, RegisterIMProvider_GUIDMatchesCLSID) {
    RegisterIMProvider();
    EXPECT_EQ(detail::GetStore().imProviderValues[L"GUID"],
              std::wstring(L"{A7322B68-D6A2-4E11-A45C-E3B20B6A2C78}"));
}

TEST_F(RegistrationTest, RegisterIMProvider_TracksCallCount) {
    RegisterIMProvider();
    RegisterIMProvider();
    EXPECT_EQ(detail::GetStore().registerIMProviderCalls, 2);
}

// ── SetDefaultIMApp Tests ─────────────────────────────────────────────────

TEST_F(RegistrationTest, SetDefaultIMApp_SetsCorrectValue) {
    SetDefaultIMApp();

    auto& store = detail::GetStore();
    EXPECT_TRUE(store.defaultIMAppSet);
    EXPECT_EQ(store.defaultIMApp, std::wstring(kAppName));
}

TEST_F(RegistrationTest, SetDefaultIMApp_AppNameMatchesExpected) {
    SetDefaultIMApp();
    EXPECT_EQ(detail::GetStore().defaultIMApp,
              std::wstring(L"OutlookIMPresencePlugin"));
}

// ── RegisterCOMServer Tests ───────────────────────────────────────────────

TEST_F(RegistrationTest, RegisterCOMServer_StoresExePath) {
    std::wstring exePath = L"C:\\Program Files\\Plugin\\OutlookIMPresencePlugin.exe";
    RegisterCOMServer(exePath);

    auto& store = detail::GetStore();
    EXPECT_TRUE(store.comServerRegistered);
    EXPECT_EQ(store.comServerExePath, exePath);
}

TEST_F(RegistrationTest, RegisterCOMServer_StoresFriendlyName) {
    RegisterCOMServer(L"C:\\test.exe");
    EXPECT_EQ(detail::GetStore().comServerFriendlyName,
              std::wstring(kFriendlyName));
}

// ── UnregisterIMProvider Tests ────────────────────────────────────────────

TEST_F(RegistrationTest, UnregisterIMProvider_ClearsRegistration) {
    RegisterIMProvider();
    ASSERT_TRUE(detail::GetStore().imProviderRegistered);

    UnregisterIMProvider();
    EXPECT_FALSE(detail::GetStore().imProviderRegistered);
    EXPECT_TRUE(detail::GetStore().imProviderValues.empty());
}

// ── UnregisterCOMServer Tests ─────────────────────────────────────────────

TEST_F(RegistrationTest, UnregisterCOMServer_ClearsRegistration) {
    RegisterCOMServer(L"C:\\test.exe");
    ASSERT_TRUE(detail::GetStore().comServerRegistered);

    UnregisterCOMServer();
    EXPECT_FALSE(detail::GetStore().comServerRegistered);
    EXPECT_TRUE(detail::GetStore().comServerExePath.empty());
}

// ── Full Cycle ────────────────────────────────────────────────────────────

TEST_F(RegistrationTest, FullCycle_RegisterAndUnregister) {
    RegisterIMProvider();
    SetDefaultIMApp();
    RegisterCOMServer(L"C:\\plugin.exe");

    auto& store = detail::GetStore();
    EXPECT_TRUE(store.imProviderRegistered);
    EXPECT_TRUE(store.defaultIMAppSet);
    EXPECT_TRUE(store.comServerRegistered);

    UnregisterIMProvider();
    UnregisterCOMServer();

    EXPECT_FALSE(store.imProviderRegistered);
    EXPECT_FALSE(store.comServerRegistered);
    // DefaultIMApp is not cleared by unregister (by design)
    EXPECT_TRUE(store.defaultIMAppSet);
}

// ── Constants Verification ────────────────────────────────────────────────

TEST_F(RegistrationTest, Constants_CLSIDMatchesIUCOfficeIntegration) {
    EXPECT_EQ(std::wstring(kCLSIDString),
              std::wstring(L"{A7322B68-D6A2-4E11-A45C-E3B20B6A2C78}"));
}

TEST_F(RegistrationTest, Constants_AppNameMatchesRegistryUtils) {
    EXPECT_EQ(std::wstring(kAppName),
              std::wstring(L"OutlookIMPresencePlugin"));
}
