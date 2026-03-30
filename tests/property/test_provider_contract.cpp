// Feature: outlook-im-presence-plugin, Property 19: IIMPresenceProvider 接口契约
// Validates: Requirements 6.1
//
// Uses StubPresenceProvider to verify the IIMPresenceProvider interface contract:
// - Connect() succeeds and IsConnected() returns true afterwards
// - Disconnect() causes IsConnected() to return false
// - QueryPresence() returns valid PresenceData for any SIP URI

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>

#include "iim_presence_provider.h"
#include "../src/stub_presence_provider.h"

using namespace OutlookIMPlugin;

// Generator: random SIP URI in the form sip:user@domain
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

// Property 19a: Connect succeeds and IsConnected returns true
RC_GTEST_PROP(ProviderContract, ConnectThenIsConnectedReturnsTrue, ()) {
    StubPresenceProvider provider;
    RC_ASSERT(!provider.IsConnected());
    bool result = provider.Connect();
    RC_ASSERT(result);
    RC_ASSERT(provider.IsConnected());
}

// Property 19b: Disconnect causes IsConnected to return false
RC_GTEST_PROP(ProviderContract, DisconnectThenIsConnectedReturnsFalse, ()) {
    StubPresenceProvider provider;
    provider.Connect();
    RC_ASSERT(provider.IsConnected());
    provider.Disconnect();
    RC_ASSERT(!provider.IsConnected());
}

// Property 19c: QueryPresence returns valid PresenceData for any random SIP URI
RC_GTEST_PROP(ProviderContract, QueryPresenceReturnsValidData, ()) {
    auto sipUri = *genSipUri();

    StubPresenceProvider provider;
    provider.Connect();

    PresenceData data = provider.QueryPresence(sipUri);

    // Availability must be a valid enum value
    int avail = static_cast<int>(data.availability);
    RC_ASSERT(avail == 3500 || avail == 4500 || avail == 6500 ||
              avail == 7500 || avail == 9500 || avail == 12500 ||
              avail == 15500 || avail == 18500);

    // Activity must be a valid enum value
    int act = static_cast<int>(data.activity);
    RC_ASSERT(act >= 0 && act <= 6);
}

// Property 19d: BatchQueryPresence returns one result per URI
RC_GTEST_PROP(ProviderContract, BatchQueryReturnsCorrectCount, ()) {
    auto uris = *rc::gen::container<std::vector<std::wstring>>(genSipUri());

    StubPresenceProvider provider;
    provider.Connect();

    auto results = provider.BatchQueryPresence(uris);
    RC_ASSERT(results.size() == uris.size());

    // Each result must have a valid availability
    for (const auto& data : results) {
        int avail = static_cast<int>(data.availability);
        RC_ASSERT(avail == 3500 || avail == 4500 || avail == 6500 ||
                  avail == 7500 || avail == 9500 || avail == 12500 ||
                  avail == 15500 || avail == 18500);
    }
}

// Property 19e: StartConversation returns false (stub behavior)
RC_GTEST_PROP(ProviderContract, StartConversationReturnsFalse, ()) {
    auto uris = *rc::gen::container<std::vector<std::wstring>>(genSipUri());
    auto modality = *rc::gen::inRange(0, 10);

    StubPresenceProvider provider;
    provider.Connect();

    RC_ASSERT(!provider.StartConversation(modality, uris));
}
