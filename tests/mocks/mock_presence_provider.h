#pragma once
// Mock IIMPresenceProvider for property and unit tests.
// Uses Google Mock to verify interactions with the communication layer.

#include <gmock/gmock.h>
#include "iim_presence_provider.h"

class MockPresenceProvider : public OutlookIMPlugin::IIMPresenceProvider {
public:
    MOCK_METHOD(bool, Connect, (), (override));
    MOCK_METHOD(void, Disconnect, (), (override));
    MOCK_METHOD(bool, IsConnected, (), (const, override));
    MOCK_METHOD(OutlookIMPlugin::PresenceData, QueryPresence, (const std::wstring&), (override));
    MOCK_METHOD(std::vector<OutlookIMPlugin::PresenceData>, BatchQueryPresence, (const std::vector<std::wstring>&), (override));
    MOCK_METHOD(void, Subscribe, (const std::vector<std::wstring>&), (override));
    MOCK_METHOD(void, Unsubscribe, (const std::vector<std::wstring>&), (override));
    MOCK_METHOD(bool, StartConversation, (int, const std::vector<std::wstring>&), (override));
    MOCK_METHOD(std::vector<OutlookIMPlugin::GroupData>, QueryGroups, (), (override));
    MOCK_METHOD(void, SetPresenceUpdateCallback, (PresenceUpdateCallback), (override));
    MOCK_METHOD(void, SetConnectionStateCallback, (ConnectionStateCallback), (override));
};
