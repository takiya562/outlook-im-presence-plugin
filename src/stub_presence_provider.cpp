#include "stub_presence_provider.h"

namespace OutlookIMPlugin {

bool StubPresenceProvider::Connect() {
    connected_ = true;
    return true;
}

void StubPresenceProvider::Disconnect() {
    connected_ = false;
}

bool StubPresenceProvider::IsConnected() const {
    return connected_;
}

PresenceData StubPresenceProvider::QueryPresence(const std::wstring& /*sipUri*/) {
    PresenceData data;
    data.availability = ContactAvailability::Offline;
    data.activity = ContactActivity::Offline;
    return data;
}

std::vector<PresenceData> StubPresenceProvider::BatchQueryPresence(const std::vector<std::wstring>& sipUris) {
    std::vector<PresenceData> results;
    results.reserve(sipUris.size());
    for (const auto& uri : sipUris) {
        results.push_back(QueryPresence(uri));
    }
    return results;
}

void StubPresenceProvider::Subscribe(const std::vector<std::wstring>& /*sipUris*/) {
    // No-op for stub
}

void StubPresenceProvider::Unsubscribe(const std::vector<std::wstring>& /*sipUris*/) {
    // No-op for stub
}

bool StubPresenceProvider::StartConversation(int /*modality*/, const std::vector<std::wstring>& /*sipUris*/) {
    return false;
}

std::vector<GroupData> StubPresenceProvider::QueryGroups() {
    return {};
}

void StubPresenceProvider::SetPresenceUpdateCallback(PresenceUpdateCallback callback) {
    presenceCallback_ = std::move(callback);
}

void StubPresenceProvider::SetConnectionStateCallback(ConnectionStateCallback callback) {
    connectionCallback_ = std::move(callback);
}

} // namespace OutlookIMPlugin
