// Property tests for CAutomation — StartConversation communication layer correctness.
// Feature: outlook-im-presence-plugin, Property 15: StartConversation 通信层消息正确性

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>
#include <gmock/gmock.h>

#include "automation.h"
#include "presence_provider_factory.h"
#include "mock_presence_provider.h"

using namespace OutlookIMPlugin;
using ::testing::_;
using ::testing::Return;

// Generator: random SIP URI in the form sip:user@domain.com
static rc::Gen<std::wstring> genSipUri() {
    return rc::gen::map(
        rc::gen::tuple(
            rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z'))),
            rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z')))
        ),
        [](const std::tuple<std::string, std::string>& parts) -> std::wstring {
            const auto& user = std::get<0>(parts);
            const auto& domain = std::get<1>(parts);
            std::wstring uri = L"sip:";
            for (char c : user) uri += static_cast<wchar_t>(c);
            uri += L"@";
            for (char c : domain) uri += static_cast<wchar_t>(c);
            uri += L".com";
            return uri;
        }
    );
}

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 15: StartConversation 通信层消息正确性
// Validates: Requirements 8.2
//
// For any random modality (0-10) and random SIP URI list, when the provider
// is connected, StartConversationSimple must forward exactly those modality
// and URIs to IIMPresenceProvider::StartConversation.
// ---------------------------------------------------------------------------

RC_GTEST_PROP(StartConversationCorrectness, ForwardsModalityAndUrisToProvider, ()) {
    // 1. Generate random modality (int 0-10) and random SIP URI list
    auto modality = *rc::gen::inRange(0, 11);
    auto uris = *rc::gen::container<std::vector<std::wstring>>(genSipUri());

    // 2. Set up MockPresenceProvider (IsConnected returns true)
    auto mockProvider = std::make_shared<testing::NiceMock<MockPresenceProvider>>();
    PresenceProviderFactory::Instance().SetProvider(mockProvider);

    ON_CALL(*mockProvider, IsConnected()).WillByDefault(Return(true));

    // Capture the arguments passed to StartConversation
    int capturedModality = -1;
    std::vector<std::wstring> capturedUris;

    EXPECT_CALL(*mockProvider, StartConversation(_, _))
        .WillOnce([&capturedModality, &capturedUris](
            int m, const std::vector<std::wstring>& u) {
            capturedModality = m;
            capturedUris = u;
            return true;
        });

    // 3. Call automation->StartConversationSimple(modality, uris)
    auto* automation = new CAutomation();
    HRESULT hr = automation->StartConversationSimple(modality, uris);
    RC_ASSERT(SUCCEEDED(hr));

    // 4. Verify mock's StartConversation was called with exactly those modality and URIs
    RC_ASSERT(capturedModality == modality);
    RC_ASSERT(capturedUris.size() == uris.size());
    for (size_t i = 0; i < uris.size(); ++i) {
        RC_ASSERT(capturedUris[i] == uris[i]);
    }

    // Cleanup
    automation->Release();
    PresenceProviderFactory::Instance().SetProvider(nullptr);
}
