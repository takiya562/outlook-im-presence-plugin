// Property tests for CLyncClient state machine.
// Covers Properties 4 and 5 from the design document.

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>
#include <gmock/gmock.h>

#include "lync_client.h"
#include "presence_provider_factory.h"
#include "mock_presence_provider.h"

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;
using ::testing::_;

// ── Spy _ILyncClientEvents sink ───────────────────────────────────────────

class SpyLyncClientEventsSink : public _ILyncClientEvents {
public:
    std::vector<ClientState> receivedStates;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (ppv) *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }

    HRESULT STDMETHODCALLTYPE OnStateChanged(ClientState newState) override {
        receivedStates.push_back(newState);
        return S_OK;
    }
};

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 4: 客户端状态与通信层连接状态同步
// Validates: Requirements 3.2, 6.2, 6.3
//
// For any random sequence of connection events (true/false booleans),
// after each event fires through the ConnectionStateCallback,
// CLyncClient.State must match: true→SignedIn, false→SignedOut.
// ---------------------------------------------------------------------------

RC_GTEST_PROP(ClientStateSync, ConnectionEventsUpdateClientState, ()) {
    // Generate a random non-empty sequence of connection events (booleans)
    auto events = *rc::gen::nonEmpty(
        rc::gen::container<std::vector<bool>>(rc::gen::arbitrary<bool>()));

    // Set up MockPresenceProvider and inject it
    auto mockProvider = std::make_shared<MockPresenceProvider>();
    PresenceProviderFactory::Instance().SetProvider(mockProvider);

    // Capture the ConnectionStateCallback when RegisterConnectionCallback is called
    IIMPresenceProvider::ConnectionStateCallback capturedCallback;
    EXPECT_CALL(*mockProvider, SetConnectionStateCallback(_))
        .WillOnce(::testing::SaveArg<0>(&capturedCallback));

    auto* client = new CLyncClient();
    client->RegisterConnectionCallback();

    RC_ASSERT(capturedCallback != nullptr);

    // Fire each event in sequence and verify state after each
    for (bool connected : events) {
        capturedCallback(connected);

        ClientState expectedState = connected
            ? ClientState::SignedIn
            : ClientState::SignedOut;

        RC_ASSERT(client->GetState() == expectedState);
    }

    // Cleanup
    client->Release();
    PresenceProviderFactory::Instance().SetProvider(nullptr);
}

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 5: 状态变更事件触发
// Validates: Requirements 3.5
//
// For any random sequence of state changes via SetState:
// - OnStateChanged fires with the correct parameter for each actual change
// - Setting the same state twice does NOT fire a duplicate event
// ---------------------------------------------------------------------------

RC_GTEST_PROP(StateChangeEvents, SetStateFiresOnStateChangedCorrectly, ()) {
    // Generate a random non-empty sequence of ClientState values
    auto states = *rc::gen::nonEmpty(
        rc::gen::container<std::vector<ClientState>>(
            rc::gen::element(
                ClientState::NotRunning,
                ClientState::Initializing,
                ClientState::SignedIn,
                ClientState::SignedOut)));

    auto* client = new CLyncClient();

    // Attach a spy _ILyncClientEvents sink
    SpyLyncClientEventsSink spy;
    client->AddSink(&spy);

    // Compute expected events: only state transitions where the new state
    // differs from the previous state should fire. Initial state is Initializing.
    std::vector<ClientState> expectedEvents;
    ClientState currentState = ClientState::Initializing;
    for (ClientState s : states) {
        if (s != currentState) {
            expectedEvents.push_back(s);
            currentState = s;
        }
    }

    // Call SetState with each state in the sequence
    for (ClientState s : states) {
        client->SetState(s);
    }

    // Verify: spy received exactly the expected events
    RC_ASSERT(spy.receivedStates.size() == expectedEvents.size());
    for (size_t i = 0; i < expectedEvents.size(); ++i) {
        RC_ASSERT(spy.receivedStates[i] == expectedEvents[i]);
    }

    // Cleanup
    client->RemoveSink(&spy);
    client->Release();
}

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 1: UpAndRunning 状态机一致性
// Validates: Requirements 1.3, 1.4, 1.5
//
// For any valid UpAndRunning value (0, 1, 2), SetUpAndRunning followed by
// GetUpAndRunning returns the same value. For a random sequence of valid
// state transitions, the value always reflects the last set value.
// Valid state mapping: 0=NotRunning, 1=Starting, 2=Running.
// ---------------------------------------------------------------------------

#include "registry_utils.h"

namespace {

// Helper: reset the in-memory stub between test iterations (non-Windows only)
void ResetUpAndRunningStub() {
#ifndef _WIN32
    OutlookIMPlugin::RegistryUtils::detail::UpAndRunningValue() = 0;
#endif
}

// Generator for valid UpAndRunning values: 0, 1, or 2
rc::Gen<DWORD> genValidUpAndRunning() {
    return rc::gen::element(DWORD(0), DWORD(1), DWORD(2));
}

} // anonymous namespace

// Property 1a: Set/Get roundtrip — for any valid value, Get returns what was Set
RC_GTEST_PROP(UpAndRunningStateMachine, SetGetRoundtrip, ()) {
    ResetUpAndRunningStub();

    auto value = *genValidUpAndRunning();

    bool ok = OutlookIMPlugin::RegistryUtils::SetUpAndRunning(value);
    RC_ASSERT(ok);

    DWORD readBack = OutlookIMPlugin::RegistryUtils::GetUpAndRunning();
    RC_ASSERT(readBack == value);
}

// Property 1b: For a random sequence of valid state values, the registry
// always reflects the most recently set value
RC_GTEST_PROP(UpAndRunningStateMachine, SequenceReflectsLastValue, ()) {
    ResetUpAndRunningStub();

    auto sequence = *rc::gen::nonEmpty(
        rc::gen::container<std::vector<DWORD>>(genValidUpAndRunning()));

    for (DWORD v : sequence) {
        bool ok = OutlookIMPlugin::RegistryUtils::SetUpAndRunning(v);
        RC_ASSERT(ok);
    }

    DWORD expected = sequence.back();
    DWORD actual = OutlookIMPlugin::RegistryUtils::GetUpAndRunning();
    RC_ASSERT(actual == expected);
}

// Property 1c: Valid state mapping — each value maps to the correct semantic
// state (0=NotRunning, 1=Starting, 2=Running) and only these three are valid
RC_GTEST_PROP(UpAndRunningStateMachine, ValidStateMappingConsistency, ()) {
    ResetUpAndRunningStub();

    auto value = *genValidUpAndRunning();

    OutlookIMPlugin::RegistryUtils::SetUpAndRunning(value);
    DWORD readBack = OutlookIMPlugin::RegistryUtils::GetUpAndRunning();

    // Verify the value is one of the three valid states
    RC_ASSERT(readBack == 0 || readBack == 1 || readBack == 2);

    // Verify semantic mapping consistency
    switch (readBack) {
        case 0: // NotRunning
            RC_ASSERT(value == 0);
            break;
        case 1: // Starting
            RC_ASSERT(value == 1);
            break;
        case 2: // Running
            RC_ASSERT(value == 2);
            break;
        default:
            RC_FAIL("Invalid UpAndRunning value");
            break;
    }
}
